import hashlib
import io
import json
import logging
import locale
import os
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path

import docx
import fitz
from docx.shared import Cm
from PIL import Image, ImageOps, UnidentifiedImageError

from job_state import canonical_path, file_version, proof_identity


OCR_INPUT_EXTENSIONS = {
    '.pdf', '.xps', '.djvu', '.djv',
    '.jpg', '.jpeg', '.jp2', '.j2k', '.jpf', '.jpx', '.jpc',
    '.png', '.tif', '.tiff', '.bmp', '.dib', '.rle',
    '.gif', '.jbig2', '.jb2', '.dcx', '.pcx',
}

WEBP_EXTENSIONS = {'.webp'}
HEIF_EXTENSIONS = {'.heic', '.heif'}
IMAGE_DOC_EXTENSIONS = {'.pdf', '.tif', '.tiff', '.jpg', '.jpeg', '.png', '.bmp'}
MUPDF_LOCK = threading.Lock()


class ConversionError(RuntimeError):
    pass


class ConversionCancelled(ConversionError):
    pass


class PermanentConversionError(ConversionError):
    pass


class SourceChanged(ConversionError):
    pass


class PublishedFileMissing(ConversionError):
    pass


class main_agregator:
    def __init__(self):
        self.init_application_path()
        self.config_path = os.path.join(self.application_path, 'config.json')
        self.log_path = os.path.join(self.application_path, 'converter.log')
        self.job_state_path = os.path.join(self.application_path, 'jobs.sqlite3')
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
        base_path = getattr(sys, '_MEIPASS', self.application_path)
        return os.path.join(base_path, relative_path)

    @staticmethod
    def _default_configuration():
        finecmd = r'C:\Program Files (x86)\ABBYY FineReader 15\FineCmd.exe'
        for root in (os.environ.get('ProgramW6432'), os.environ.get('ProgramFiles'),
                     os.environ.get('ProgramFiles(x86)')):
            if not root:
                continue
            candidates = (
                Path(root) / 'ABBYY FineReader 16' / 'FineReaderOCR.exe',
                Path(root) / 'ABBYY FineReader 15' / 'FineCmd.exe',
                Path(root) / 'ABBYY FineReader 15' / 'App' / 'FineReader' / 'FineCmd.exe',
            )
            installed = next((str(path) for path in candidates if path.is_file()), None)
            if installed:
                finecmd = installed
                break
        return {
            'finecmd_path': finecmd,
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
            'max_attempts': 3,
            'imagemagick_path': '',
            'text_output_format': 'docx',
            'cleanup_pdf': False,
            'cleanup_pdf_days': 30,
            'cleanup_word': False,
            'cleanup_word_days': 30,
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
        self.delay = self._config_int('delay', 1)
        self.toText = bool(self.cfg['toText'])
        self.toImg = bool(self.cfg['toImg'])
        self.toTextUsePrefix = bool(self.cfg['toTextUsePrefix'])
        self.toImgUsePrefix = bool(self.cfg['toImgUsePrefix'])
        self.toTextPrefix = str(self.cfg['toTextPrefix'])
        self.toImgPrefix = str(self.cfg['toImgPrefix'])
        self.dpi = self._config_int('dpi', 75, 600)
        self.finecmd_timeout = self._config_int('finecmd_timeout', 30)
        self.file_stable_seconds = self._config_int('file_stable_seconds', 1)
        self.retry_delay = self._config_int('retry_delay', 1, 3600)
        self.max_attempts = self._config_int('max_attempts', 1, 10)
        output_format = self.cfg.get('text_output_format')
        self.text_output_format = 'doc' if output_format == 'doc' else 'docx'
        self.cleanup_pdf = self.cfg.get('cleanup_pdf') is True
        self.cleanup_pdf_days = self._config_int('cleanup_pdf_days', 1, 3650)
        self.cleanup_word = self.cfg.get('cleanup_word') is True
        self.cleanup_word_days = self._config_int('cleanup_word_days', 1, 3650)
        magick = self.cfg.get('imagemagick_path')
        self.imagemagick_path = os.path.abspath(magick) if isinstance(magick, str) and magick else None
        self.same_input_paths = canonical_path(self.input_path_img) == canonical_path(self.input_path_txt)

    def _config_int(self, key, minimum, maximum=None):
        try:
            value = int(self.cfg.get(key))
        except (TypeError, ValueError, OverflowError):
            value = self._default_configuration()[key]
        value = max(minimum, value)
        return value if maximum is None else min(maximum, value)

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
        if self.toText and not os.path.isfile(self.finecmd_path):
            errors.append(f'FineCmd.exe или FineReaderOCR.exe не найден: {self.finecmd_path}')
        return errors

    @staticmethod
    def is_supported_ocr_file(filepath):
        return Path(filepath).suffix.lower() in (
            OCR_INPUT_EXTENSIONS | WEBP_EXTENSIONS | HEIF_EXTENSIONS
        )

    @staticmethod
    def is_supported_image_doc_file(filepath):
        return Path(filepath).suffix.lower() in (
            IMAGE_DOC_EXTENSIONS | WEBP_EXTENSIONS | HEIF_EXTENSIONS
        )

    def output_name(self, filepath, mode):
        suffix = f'text.{self.text_output_format}' if mode == 'P2T' else 'images.docx'
        return f'{Path(filepath).name}_{suffix}'

    @staticmethod
    def _check_cancelled(stop_event):
        if stop_event is not None and stop_event.is_set():
            raise ConversionCancelled('Операция остановлена пользователем')

    @staticmethod
    def _check_source(filepath, version):
        try:
            actual = file_version(os.stat(filepath, follow_symlinks=False))
        except FileNotFoundError as exc:
            raise SourceChanged('Исходный файл исчез во время обработки') from exc
        if actual is None or (version is not None and actual != version):
            raise SourceChanged('Исходный файл изменился во время обработки')
        return actual

    @classmethod
    def _copy_file(cls, source, target, stop_event, flush=False, prove=False):
        digest = hashlib.sha256() if prove else None
        with open(source, 'rb') as input_file, open(target, 'wb') as output_file:
            identity = proof_identity(os.fstat(input_file.fileno())) if prove and not flush else None
            while True:
                cls._check_cancelled(stop_event)
                data = input_file.read(1024 * 1024)
                if not data:
                    break
                output_file.write(data)
                if digest is not None:
                    digest.update(data)
            if flush:
                output_file.flush()
                os.fsync(output_file.fileno())
            if digest is not None and not flush:
                confirmed = proof_identity(os.fstat(input_file.fileno()))
                if confirmed and identity == confirmed:
                    return f'{confirmed}:{digest.hexdigest()}'
        if digest is not None and flush:
            identity = proof_identity(os.stat(target, follow_symlinks=False))
            if identity:
                return f'{identity}:{digest.hexdigest()}'
        return ''

    def _prepare_input(self, filepath, workspace, version, stop_event, receipt=None):
        suffix = Path(filepath).suffix.lower()
        staged = workspace / ('source' + suffix)
        proof = self._copy_file(filepath, staged, stop_event, prove=receipt is not None and suffix == '.pdf')
        self._check_source(filepath, version)
        if receipt is not None:
            receipt.source = proof

        if suffix in WEBP_EXTENSIONS:
            normalized = workspace / 'source.png'
            try:
                with Image.open(staged, formats=['WEBP']) as image:
                    if image.n_frames != 1:
                        raise PermanentConversionError('Поддерживаются только статические WebP')
                    oriented = ImageOps.exif_transpose(image)
                    if oriented.mode == 'RGBA':
                        background = Image.new('RGB', oriented.size, 'white')
                        background.paste(oriented, mask=oriented.getchannel('A'))
                        oriented = background
                    oriented.save(normalized, format='PNG')
            except (UnidentifiedImageError, Image.DecompressionBombError) as exc:
                raise PermanentConversionError('Не удалось декодировать WebP') from exc
            return normalized

        if suffix in HEIF_EXTENSIONS:
            if not self.imagemagick_path or not os.path.isfile(self.imagemagick_path):
                raise PermanentConversionError('Для HEIC/HEIF требуется ImageMagick с поддержкой HEIC')
            normalized = workspace / 'source.tiff'
            try:
                self._run_command([
                    self.imagemagick_path, f'heic:{staged}', '-auto-orient',
                    '-background', 'white', '-alpha', 'remove', '-alpha', 'off',
                    '-compress', 'LZW', str(normalized),
                ], stop_event)
            except ConversionCancelled:
                raise
            except ConversionError as exc:
                raise ConversionError(f'Ошибка преобразования HEIC/HEIF: {exc}') from exc
            if not normalized.is_file() or normalized.stat().st_size == 0:
                raise ConversionError('ImageMagick не создал TIFF из HEIC/HEIF')
            return normalized

        return staged

    def _publish(self, staged, output, filepath, version, stop_event, receipt=None, replace_existing=True):
        with staged.open('rb') as snapshot:
            expected_size = os.fstat(snapshot.fileno()).st_size
            expected_header = snapshot.read(8)
        descriptor, name = tempfile.mkstemp(prefix='pdf2word-export-', suffix='.tmp', dir=output.parent)
        os.close(descriptor)
        ready = Path(name)
        try:
            proof = self._copy_file(staged, ready, stop_event, flush=True, prove=receipt is not None)
            self._check_source(filepath, version)
            self._check_cancelled(stop_event)
            if replace_existing:
                os.replace(ready, output)
            else:
                # Windows rename preserves an existing destination.
                os.rename(ready, output)
        finally:
            ready.unlink(missing_ok=True)

        info = self._verify_published(output, expected_size, expected_header, stop_event)
        if receipt is not None:
            receipt.output = proof if proof and proof_identity(info) == proof.rpartition(':')[0] else ''
            receipt.output_path = os.path.normcase(os.path.join(canonical_path(output.parent), output.name))

    def _verify_published(self, output, expected_size, expected_header, stop_event):
        # A Windows SMB client can briefly cache a negative lookup after a rename.
        delays = (0, 0.5, 1, 2, 3, 4) if str(output).startswith('\\\\') else (0,)
        for attempt, delay in enumerate(delays):
            if delay:
                if stop_event is None:
                    time.sleep(delay)
                else:
                    stop_event.wait(delay)
            self._check_cancelled(stop_event)
            try:
                with output.open('rb') as published:
                    info = os.fstat(published.fileno())
                    if file_version(info) is None:
                        raise ConversionError(f'Результат недоступен как обычный видимый файл: {output}')
                    if info.st_size != expected_size or published.read(8) != expected_header:
                        raise ConversionError(f'Опубликованный файл отличается от подготовленного: {output}')
                    return info
            except OSError as exc:
                message = f'Не удалось повторно открыть результат по конечному пути {output}: {exc}'
                if not isinstance(exc, FileNotFoundError):
                    raise ConversionError(message) from exc
                if attempt == len(delays) - 1:
                    raise PublishedFileMissing(message) from exc

    def _publish_text(self, staged, output, filepath, version, stop_event, receipt):
        try:
            self._publish(staged, output, filepath, version, stop_event, receipt)
            return output
        except PublishedFileMissing:
            if os.name != 'nt':
                raise
            self.logger.warning('Основное имя результата недоступно после экспорта: %s', output)
        name = filepath.stem
        if filepath.suffix.lower() != '.pdf':
            name += '_' + filepath.suffix.lstrip('.')
        fallback = output.with_name(f'{name}_распознано{output.suffix}')
        try:
            self._publish(staged, fallback, filepath, version, stop_event, receipt, replace_existing=False)
        except FileExistsError:
            token = uuid.uuid4().hex[:8]
            fallback = output.with_name(f'{name}_распознано_{token}{output.suffix}')
            self._publish(staged, fallback, filepath, version, stop_event, receipt, replace_existing=False)
        return fallback

    @staticmethod
    def _check_document(document):
        if document.needs_pass:
            raise PermanentConversionError('Документ защищён паролем')
        if not document.page_count:
            raise PermanentConversionError('В документе нет страниц')

    @staticmethod
    def _open_document(staged):
        try:
            return fitz.open(str(staged))
        except fitz.FileDataError as exc:
            raise PermanentConversionError('Файл повреждён или имеет неверный формат') from exc

    def save_to_docx_as_img(self, filepath, dpi, stop_event=None, version=None, receipt=None):
        if not self.is_supported_image_doc_file(filepath):
            raise PermanentConversionError('Неподдерживаемый формат для режима «В изображения»')
        filepath = Path(filepath).absolute()
        version = self._check_source(filepath, version)
        output = Path(self.output_path_img) / self.output_name(filepath, 'P2I')
        output.parent.mkdir(parents=True, exist_ok=True)

        with tempfile.TemporaryDirectory(prefix='pdf2word-') as temp_dir:
            workspace = Path(temp_dir)
            staged = self._prepare_input(filepath, workspace, version, stop_event, receipt)
            result = workspace / 'result.docx'
            self._render_document(staged, result, dpi, stop_event)
            self._validate_docx(result)
            self._publish(result, output, filepath, version, stop_event, receipt)
        return str(output)

    def _render_document(self, source, output, dpi, stop_event):
        document = docx.Document()
        section = document.sections[0]
        section.top_margin = section.bottom_margin = Cm(0.5)
        section.left_margin = section.right_margin = Cm(0.5)
        max_width = section.page_width - section.left_margin - section.right_margin
        max_height = section.page_height - section.top_margin - section.bottom_margin - Cm(0.2)
        with MUPDF_LOCK, self._open_document(source) as pages:
            self._check_document(pages)
            for index, page in enumerate(pages):
                self._check_cancelled(stop_event)
                area = page.rect.width * page.rect.height
                if area <= 0:
                    raise PermanentConversionError('Некорректный размер страницы')
                max_dpi = int(72 * (50_000_000 / area) ** 0.5)
                if max_dpi < 1:
                    raise PermanentConversionError('Слишком большая страница для растеризации')
                pixmap = page.get_pixmap(dpi=min(int(dpi), max_dpi), colorspace=fitz.csRGB, alpha=False)
                ratio = pixmap.width / pixmap.height
                width = int(min(max_width, max_height * ratio))
                picture = io.BytesIO(pixmap.tobytes('jpg'))
                paragraph = document.add_paragraph()
                paragraph.add_run().add_picture(picture, width=width)
                paragraph.paragraph_format.page_break_before = index > 0
                paragraph.paragraph_format.space_after = Cm(0)
        self._check_cancelled(stop_event)
        document.save(output)

    def _run_command(self, args, stop_event):
        self._check_cancelled(stop_event)
        flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        with tempfile.TemporaryFile() as output:
            try:
                with subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=output,
                                      stderr=subprocess.STDOUT, creationflags=flags) as process:
                    deadline = time.monotonic() + self.finecmd_timeout
                    try:
                        while process.poll() is None:
                            self._check_cancelled(stop_event)
                            remaining = deadline - time.monotonic()
                            if remaining <= 0:
                                raise ConversionError(f'Таймаут программы ({self.finecmd_timeout} сек.)')
                            if stop_event is None:
                                time.sleep(min(0.2, remaining))
                            else:
                                stop_event.wait(min(0.2, remaining))
                        self._check_cancelled(stop_event)
                    finally:
                        if process.poll() is None:
                            process.kill()
                    returncode = process.returncode
            except OSError as exc:
                raise ConversionError(f'Не удалось выполнить {Path(args[0]).name}: {exc}') from exc
            size = output.seek(0, os.SEEK_END)
            output.seek(max(0, size - 8192))
            captured = output.read()
            try:
                details = captured.decode('utf-8').strip()
            except UnicodeDecodeError:
                details = captured.decode(locale.getpreferredencoding(False), errors='replace').strip()
        if returncode != 0:
            raise ConversionError(f'Код завершения {returncode}. {details[-500:]}')
        return details

    @staticmethod
    def _read_report(report):
        try:
            data = report.read_bytes()
        except OSError:
            return ''
        if data.startswith((b'\xff\xfe', b'\xfe\xff')):
            return data.decode('utf-16', errors='replace').strip()
        return data.decode('utf-8-sig', errors='replace').strip()

    @staticmethod
    def _parse_report(report_text):
        try:
            return ET.fromstring(report_text)
        except ET.ParseError:
            return None

    @staticmethod
    def _report_reason(report):
        if report is None:
            return ''
        for element in report.iter():
            tag = element.tag.rsplit('}', 1)[-1].lower()
            if tag in ('error', 'errormessage', 'exception'):
                message = (element.get('message') or element.get('description')
                           or ' '.join(element.itertext()) or element.get('code', ''))
                if message.strip():
                    return ' '.join(message.split())[:300]
        operations = report.findall('.//taOperation')
        return operations[-1].get('class', '') if operations else ''

    @staticmethod
    def _validate_fine_reader_output(result, report):
        if not result.is_file():
            raise ConversionError('FineCmd завершился без создания выходного файла')
        size = result.stat().st_size
        export = report.find('.//exportFilesInfo') if report is not None else None
        if export is not None:
            reported_size = export.get('totalFileSize') or ''
            if reported_size.isdecimal() and size != int(reported_size):
                raise ConversionError('Размер файла отличается от размера в отчёте ABBYY')
        if result.suffix == '.docx':
            main_agregator._validate_docx(result)
            return
        with result.open('rb') as saved:
            header = saved.read(32)
            if header.startswith(b'{\\rtf'):
                saved.seek(max(0, size - 1024))
                if saved.read().rstrip(b' \t\r\n\x00').endswith(b'}'):
                    return
            elif header.startswith(bytes.fromhex('D0CF11E0A1B11AE1')):
                sector_shift = int.from_bytes(header[30:32], 'little')
                if sector_shift in (9, 12):
                    sector_size = 1 << sector_shift
                    if size >= sector_size * 2 and size % sector_size == 0:
                        return
        raise ConversionError('FineCmd создал неполный или некорректный DOC')

    @staticmethod
    def _validate_docx(result):
        try:
            with zipfile.ZipFile(result) as archive:
                if 'word/document.xml' not in archive.namelist() or archive.testzip() is not None:
                    raise ConversionError('Созданный DOCX повреждён')
            docx.Document(result)
        except (ValueError, KeyError, zipfile.BadZipFile) as exc:
            raise ConversionError('Созданный DOCX не удалось открыть') from exc

    def save_to_doc_as_text(self, filepath, stop_event=None, version=None, receipt=None):
        if not self.is_supported_ocr_file(filepath):
            raise PermanentConversionError('Неподдерживаемый формат для режима «В текст»')
        if not os.path.isfile(self.finecmd_path):
            raise ConversionError(f'FineCmd.exe или FineReaderOCR.exe не найден: {self.finecmd_path}')

        filepath = Path(filepath).absolute()
        version = self._check_source(filepath, version)
        output = Path(self.output_path_text) / self.output_name(filepath, 'P2T')
        output.parent.mkdir(parents=True, exist_ok=True)

        with tempfile.TemporaryDirectory(prefix='pdf2word-') as temp_dir:
            workspace = Path(temp_dir)
            staged = self._prepare_input(filepath, workspace, version, stop_event, receipt)
            if staged.suffix == '.pdf':
                with MUPDF_LOCK, self._open_document(staged) as pdf:
                    self._check_document(pdf)
            result = workspace / f'result.{self.text_output_format}'
            report = workspace / 'report.xml'
            details = ''
            try:
                details = self._run_command([
                    os.path.abspath(self.finecmd_path), str(staged), '/lang', 'russian', 'english',
                    '/out', str(result), '/report', str(report), '/quit',
                ], stop_event)
                self._validate_fine_reader_output(result, self._parse_report(self._read_report(report)))
                output = self._publish_text(result, output, filepath, version, stop_event, receipt)
            except (ConversionCancelled, SourceChanged):
                raise
            except (ConversionError, OSError) as exc:
                report_text = self._read_report(report)
                self.logger.error('Диагностика FineCmd для %s:\n%s\n%s',
                                  filepath, report_text, details)
                reason = self._report_reason(self._parse_report(report_text))
                if reason and isinstance(exc, ConversionError):
                    raise ConversionError(f'{exc}. Отчёт ABBYY: {reason}') from exc
                raise
        return str(output)


def ctime():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')
