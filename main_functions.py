import json
import logging
import os
import subprocess
import sys
import tempfile
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path

import docx
import fitz
from docx.shared import Cm


OCR_INPUT_EXTENSIONS = {
    '.pdf', '.xps', '.djvu', '.djv',
    '.jpg', '.jpeg', '.jp2', '.j2k', '.jpf', '.jpx', '.jpc',
    '.png', '.tif', '.tiff', '.bmp', '.dib', '.rle',
    '.gif', '.jbig2', '.jb2', '.dcx', '.pcx',
}

PDF_EXTENSIONS = {'.pdf'}


class ConversionError(RuntimeError):
    pass


class ConversionCancelled(ConversionError):
    pass


class main_agregator:
    def __init__(self):
        self.init_application_path()
        self.config_path = os.path.join(self.application_path, 'config.json')
        self.log_path = os.path.join(self.application_path, 'converter.log')
        self.logger = self._create_logger()
        self.read_create_config()

    def _create_logger(self):
        logger = logging.getLogger('FineReaderAutoConvert')
        logger.setLevel(logging.INFO)
        if not logger.handlers:
            handler = RotatingFileHandler(
                self.log_path,
                maxBytes=5 * 1024 * 1024,
                backupCount=5,
                encoding='utf-8',
            )
            handler.setFormatter(logging.Formatter('%(asctime)s [%(levelname)s] %(message)s'))
            logger.addHandler(handler)
        return logger

    def init_application_path(self):
        if getattr(sys, 'frozen', False):
            application_path = os.path.dirname(sys.executable)
        else:
            application_path = os.path.dirname(os.path.abspath(__file__))
        self.application_path = application_path
        self.icon = self.resource_path('document-convert.png')

    def resource_path(self, relative_path):
        base_path = getattr(sys, '_MEIPASS', os.path.abspath('.'))
        return os.path.join(base_path, relative_path)

    @staticmethod
    def _default_configuration():
        return {
            'finecmd_path': r'C:\Program Files (x86)\ABBYY FineReader 15\FineCmd.exe',
            'input_folder_txt': r'C:\scan',
            'input_folder_img': r'C:\scan',
            'export_wordimages_folder': r'C:\scan\word',
            'export_wordtext_folder': r'C:\scan\word',
            'delay': 1,
            'toText': True,
            'toImg': False,
            'toTextUsePrefix': False,
            'toImgUsePrefix': False,
            'toTextPrefix': '2txt',
            'toImgPrefix': '2img',
            'dpi': 75,
            'finecmd_timeout': 600,
            'file_stable_seconds': 2,
            'retry_delay': 10,
        }

    def read_create_config(self):
        defaults = self._default_configuration()
        cfg = {}

        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, 'r', encoding='utf-8') as configfile:
                    loaded = json.load(configfile)
                    if isinstance(loaded, dict):
                        cfg = loaded
                    else:
                        raise ValueError('config.json должен содержать JSON-объект')
            except Exception:
                self.logger.exception('Не удалось прочитать config.json; используются настройки по умолчанию')
                self._backup_broken_config()

        self.cfg = defaults.copy()
        self.cfg.update(cfg)
        self._apply_config_values()

        # Записываем новые параметры в старые конфиги без потери пользовательских значений.
        if self.cfg != cfg:
            self.write_config_to_file()

    def _backup_broken_config(self):
        if not os.path.exists(self.config_path):
            return
        try:
            stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            os.replace(self.config_path, f'{self.config_path}.broken_{stamp}')
        except OSError:
            self.logger.exception('Не удалось сохранить поврежденный config.json')

    def _apply_config_values(self):
        self.finecmd_path = str(self.cfg['finecmd_path'])
        self.input_path_txt = str(self.cfg['input_folder_txt'])
        self.input_path_img = str(self.cfg['input_folder_img'])
        self.output_path_text = str(self.cfg['export_wordtext_folder'])
        self.output_path_img = str(self.cfg['export_wordimages_folder'])
        self.delay = max(1, int(self.cfg['delay']))
        self.toText = bool(self.cfg['toText'])
        self.toImg = bool(self.cfg['toImg'])
        self.toTextUsePrefix = bool(self.cfg['toTextUsePrefix'])
        self.toImgUsePrefix = bool(self.cfg['toImgUsePrefix'])
        self.toTextPrefix = str(self.cfg['toTextPrefix'])
        self.toImgPrefix = str(self.cfg['toImgPrefix'])
        self.dpi = max(75, int(self.cfg['dpi']))
        self.finecmd_timeout = max(30, int(self.cfg.get('finecmd_timeout', 600)))
        self.file_stable_seconds = max(1, int(self.cfg.get('file_stable_seconds', 2)))
        self.retry_delay = max(1, int(self.cfg.get('retry_delay', 10)))
        self.same_input_paths = os.path.normcase(os.path.abspath(self.input_path_img)) == os.path.normcase(
            os.path.abspath(self.input_path_txt)
        )
        self.same_output_paths = os.path.normcase(os.path.abspath(self.output_path_text)) == os.path.normcase(
            os.path.abspath(self.output_path_img)
        )

    def write_config_to_file(self):
        os.makedirs(os.path.dirname(self.config_path) or '.', exist_ok=True)
        fd, temp_path = tempfile.mkstemp(prefix='config_', suffix='.tmp', dir=os.path.dirname(self.config_path) or '.')
        try:
            with os.fdopen(fd, 'w', encoding='utf-8') as configfile:
                json.dump(self.cfg, configfile, ensure_ascii=False, indent=2)
                configfile.flush()
                os.fsync(configfile.fileno())
            os.replace(temp_path, self.config_path)
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            raise

    def validate_runtime_paths(self):
        errors = []
        if self.toText:
            if not os.path.isfile(self.finecmd_path):
                errors.append(f'FineCmd.exe не найден: {self.finecmd_path}')
            if not os.path.isdir(self.input_path_txt):
                errors.append(f'Папка импорта текста недоступна: {self.input_path_txt}')
            try:
                os.makedirs(self.output_path_text, exist_ok=True)
            except OSError as exc:
                errors.append(f'Невозможно создать папку экспорта текста: {exc}')
        if self.toImg:
            if not os.path.isdir(self.input_path_img):
                errors.append(f'Папка импорта изображений недоступна: {self.input_path_img}')
            try:
                os.makedirs(self.output_path_img, exist_ok=True)
            except OSError as exc:
                errors.append(f'Невозможно создать папку экспорта изображений: {exc}')
        return errors

    @staticmethod
    def is_supported_ocr_file(filepath):
        return Path(filepath).suffix.lower() in OCR_INPUT_EXTENSIONS

    @staticmethod
    def is_supported_image_doc_file(filepath):
        return Path(filepath).suffix.lower() in PDF_EXTENSIONS

    def save_to_docx_as_img(self, filepath, dpi, stop_event=None):
        if not self.is_supported_image_doc_file(filepath):
            raise ConversionError('Режим «изображения в Word» поддерживает только PDF')

        filepath = os.path.abspath(filepath)
        filename = os.path.basename(filepath)
        output_file = os.path.join(self.output_path_img, f'{filename}_images.docx')
        temp_images = []
        pdfdoc = None

        try:
            pdfdoc = fitz.open(filepath)
            docxdoc = docx.Document()
            for section in docxdoc.sections:
                section.top_margin = Cm(0.5)
                section.bottom_margin = Cm(0.5)
                section.left_margin = Cm(0.5)
                section.right_margin = Cm(0.5)

            for page_index in range(len(pdfdoc)):
                if stop_event is not None and stop_event.is_set():
                    raise ConversionCancelled('Операция остановлена пользователем')
                fd, outpath = tempfile.mkstemp(suffix='.jpg')
                os.close(fd)
                temp_images.append(outpath)

                page = pdfdoc.load_page(page_index)
                pix = page.get_pixmap(dpi=int(dpi), alpha=False)
                pix.save(outpath)
                if page.rect.width > page.rect.height:
                    docxdoc.add_picture(outpath, width=Cm(21))
                else:
                    docxdoc.add_picture(outpath, height=Cm(27))

            os.makedirs(self.output_path_img, exist_ok=True)
            docxdoc.save(output_file)
            return output_file
        except Exception as exc:
            raise ConversionError(f'Ошибка создания DOCX с изображениями: {exc}') from exc
        finally:
            if pdfdoc is not None:
                try:
                    pdfdoc.close()
                except Exception:
                    self.logger.exception('Ошибка закрытия PDF %s', filepath)
            for temp_image in temp_images:
                try:
                    os.unlink(temp_image)
                except OSError:
                    pass

    def save_to_doc_as_text(self, filepath, stop_event=None):
        if not self.is_supported_ocr_file(filepath):
            raise ConversionError(f'Неподдерживаемый FineReader формат: {Path(filepath).suffix or "без расширения"}')
        if not os.path.isfile(self.finecmd_path):
            raise ConversionError(f'FineCmd.exe не найден: {self.finecmd_path}')

        os.makedirs(self.output_path_text, exist_ok=True)
        filepath = os.path.abspath(filepath)
        output_file = os.path.join(self.output_path_text, os.path.basename(filepath) + '_text.doc')

        report_fd, report_file = tempfile.mkstemp(prefix='finecmd_', suffix='.report.txt')
        os.close(report_fd)
        args = [
            self.finecmd_path,
            filepath,
            '/lang', 'russian', 'english',
            '/out', output_file,
            '/report', report_file,
            '/quit',
        ]

        startupinfo = None
        creationflags = 0
        if os.name == 'nt':
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)

        try:
            process = subprocess.Popen(
                args,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                errors='replace',
                startupinfo=startupinfo,
                creationflags=creationflags,
            )
            started_at = datetime.now().timestamp()
            while process.poll() is None:
                if stop_event is not None and stop_event.is_set():
                    process.terminate()
                    try:
                        process.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        process.kill()
                        process.wait(timeout=5)
                    try:
                        os.unlink(report_file)
                    except OSError:
                        pass
                    raise ConversionCancelled('FineCmd остановлен пользователем')
                if datetime.now().timestamp() - started_at > self.finecmd_timeout:
                    process.kill()
                    process.wait(timeout=5)
                    try:
                        os.unlink(report_file)
                    except OSError:
                        pass
                    raise ConversionError(
                        f'FineCmd превысил таймаут {self.finecmd_timeout} сек. и был остановлен'
                    )
                if stop_event is not None:
                    stop_event.wait(0.25)
                else:
                    import time
                    time.sleep(0.25)
            stdout, stderr = process.communicate()
            returncode = process.returncode
        except ConversionError:
            raise
        except OSError as exc:
            try:
                os.unlink(report_file)
            except OSError:
                pass
            raise ConversionError(f'Не удалось запустить FineCmd: {exc}') from exc

        report_text = ''
        try:
            with open(report_file, 'r', encoding='utf-8', errors='replace') as report:
                report_text = report.read().strip()
        except OSError:
            pass
        finally:
            try:
                os.unlink(report_file)
            except OSError:
                pass

        if returncode != 0:
            details = report_text or stderr.strip() or stdout.strip() or 'нет диагностического сообщения'
            raise ConversionError(f'FineCmd завершился с кодом {returncode}: {details[:1000]}')
        if not os.path.exists(output_file):
            details = report_text or stderr.strip() or stdout.strip()
            raise ConversionError(f'FineCmd завершился без создания выходного файла. {details[:1000]}')
        return output_file


def ctime():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')
