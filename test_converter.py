import logging
import os
import stat
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from threading import Event, Timer
from types import SimpleNamespace
from unittest.mock import patch

import docx
import fitz
from PIL import Image
from PyQt5 import QtCore, QtWidgets

from job_state import JobState, canonical_path, file_version
from main_functions import (
    ConversionCancelled, ConversionError, PermanentConversionError, SourceChanged, main_agregator,
)
from main_window import IDENTITY_REFRESH_SECONDS, Ui_MainWindow, Worker


class ConverterTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.incoming = self.root / 'incoming'
        self.incoming.mkdir()
        self.converter = object.__new__(main_agregator)
        self.converter.application_path = str(self.root)
        self.converter.config_path = str(self.root / 'config.json')
        self.converter.job_state_path = str(self.root / 'jobs.sqlite3')
        self.converter.icon = ''
        self.converter.logger = logging.getLogger('converter-tests')
        self.converter.logger.disabled = True
        self.converter.cfg = dict(
            self.converter._default_configuration(),
            finecmd_path=sys.executable,
            input_folder_txt=str(self.incoming), input_folder_img=str(self.incoming),
            export_wordtext_folder=str(self.root / 'output'),
            export_wordimages_folder=str(self.root / 'output'),
            toText=True, toImg=True,
        )
        self.converter._apply_config_values()
        self.source = self.incoming / 'скан.pdf'
        with fitz.open() as pdf:
            pdf.new_page()
            pdf.new_page(width=800, height=500)
            pdf.save(str(self.source))

    def test_scans_initial_file_and_keeps_each_mode_and_retry_across_restart(self):
        cfg = self.converter
        text_calls = []
        image_calls = []

        def text_error(path, *args):
            text_calls.append(path)
            raise ConversionError('temporary')

        with patch.object(cfg, 'save_to_doc_as_text', side_effect=text_error), patch.object(
            cfg, 'save_to_docx_as_img', side_effect=lambda path, *args: image_calls.append(path),
        ), patch('main_window.time.monotonic') as monotonic, patch('main_window.time.time') as clock:
            def poll(worker, tick):
                monotonic.return_value = clock.return_value = tick
                destinations = [(mode, canonical_path(target), prefix, accepts)
                                for mode, _, target, prefix, accepts in worker._modes()]
                with os.scandir(self.incoming) as entries:
                    worker._process_scan(self.state, list(entries), canonical_path(self.incoming), destinations)

            self.state = JobState(cfg.job_state_path)
            try:
                first = Worker(cfg, 'both')
                poll(first, 0)
                self.assertEqual(len(text_calls), 0)
                poll(first, 2)
                self.assertEqual((len(text_calls), len(image_calls)), (1, 1))
            finally:
                self.state.close()

            self.state = JobState(cfg.job_state_path)
            try:
                restarted = Worker(cfg, 'both')
                for tick in (3, 5, 11, 12, 31, 32, 99):
                    poll(restarted, tick)
                self.assertEqual((len(text_calls), len(image_calls)), (3, 1))

                with self.source.open('ab') as stream:
                    stream.write(b'new version')
                poll(restarted, 100)
                poll(restarted, 102)
                self.assertEqual((len(text_calls), len(image_calls)), (4, 2))
            finally:
                self.state.close()

    def test_permanent_failure_is_terminal_and_reset_is_selective(self):
        key = ('source', 'target', 'P2T')
        with patch.object(self.converter, 'save_to_doc_as_text',
                          side_effect=PermanentConversionError('password')) as convert:
            worker = Worker(self.converter, 'both')
            state = JobState(self.converter.job_state_path)
            try:
                worker._process_job(state, key, 'v1', self.source)
                Worker(self.converter, 'both')._process_job(state, key, 'v1', self.source)
                self.assertEqual(convert.call_count, 1)
                self.assertEqual(state.get(key, 'v1'), ('failed', 1, 0))
                completed = ('source', 'target', 'P2I')
                state.save(completed, 'v1', 'done', 0)
                state.reset_failures()
                self.assertIsNone(state.get(key, 'v1'))
                self.assertEqual(state.get(completed, 'v1'), ('done', 0, 0))
            finally:
                state.close()

    def test_interrupted_last_attempt_does_not_run_again(self):
        state = JobState(self.converter.job_state_path)
        key = ('source', 'target', 'P2T')
        try:
            state.save(key, 'v1', 'running', 3)
            with patch.object(self.converter, 'save_to_doc_as_text') as convert:
                Worker(self.converter, 'both')._process_job(state, key, 'v1', self.source)
                convert.assert_not_called()
            self.assertEqual(state.get(key, 'v1'), ('failed', 3, 0))
        finally:
            state.close()

    def test_scanner_version_matches_converter_version(self):
        cfg = self.converter
        worker = Worker(cfg, 'img')
        target = canonical_path(cfg.output_path_img)
        input_folder = canonical_path(self.incoming)
        modes = [('P2I', target, '', cfg.is_supported_image_doc_file)]
        state = JobState(cfg.job_state_path)
        try:
            with patch('main_window.time.monotonic', side_effect=[0, 3]):
                for _ in range(2):
                    with os.scandir(self.incoming) as entries:
                        worker._process_scan(state, list(entries), input_folder, modes)
            result = Path(cfg.output_path_img) / cfg.output_name(self.source, 'P2I')
            self.assertEqual(len(docx.Document(result).inline_shapes), 2)
        finally:
            state.close()

    def test_scanner_ignores_service_names_and_windows_attributes(self):
        data = self.source.read_bytes()
        for name in ('~$scanner.pdf', '.scanner.pdf'):
            (self.incoming / name).write_bytes(data)
        if os.name == 'nt':
            for name, flag in (('hidden.pdf', '+H'), ('system.pdf', '+S')):
                path = self.incoming / name
                path.write_bytes(data)
                subprocess.run(['attrib.exe', flag, str(path)], check=True)
                self.addCleanup(subprocess.run, ['attrib.exe', '-' + flag[1:], str(path)], check=True)

        cfg = self.converter
        worker = Worker(cfg, 'img')
        target = canonical_path(cfg.output_path_img)
        input_folder = canonical_path(self.incoming)
        modes = [('P2I', target, '', cfg.is_supported_image_doc_file)]
        state = JobState(cfg.job_state_path)
        try:
            with patch('main_window.time.monotonic', side_effect=[0, 3]):
                for _ in range(2):
                    with os.scandir(self.incoming) as entries:
                        worker._process_scan(state, list(entries), input_folder, modes)
            self.assertEqual(list(Path(cfg.output_path_img).iterdir()),
                             [Path(cfg.output_path_img) / cfg.output_name(self.source, 'P2I')])
            self.assertEqual(state.connection.execute('SELECT COUNT(*) FROM jobs').fetchone(), (1,))
        finally:
            state.close()

    def test_temporary_file_attribute_has_no_input_version(self):
        temporary = SimpleNamespace(st_mode=stat.S_IFREG, st_file_attributes=stat.FILE_ATTRIBUTE_TEMPORARY)
        self.assertIsNone(file_version(temporary))

    def test_scanner_only_refreshes_identity_when_needed(self):
        cfg = self.converter
        worker = Worker(cfg, 'img')
        target = canonical_path(cfg.output_path_img)
        input_folder = canonical_path(self.incoming)
        modes = [('P2I', target, '', cfg.is_supported_image_doc_file)]
        info = self.source.stat()
        common = dict(st_mode=info.st_mode, st_size=info.st_size, st_mtime_ns=info.st_mtime_ns,
                      st_ctime_ns=info.st_ctime_ns)
        listing = SimpleNamespace(st_ino=0, **common)
        first = SimpleNamespace(st_ino=10, **common)
        replaced = SimpleNamespace(st_ino=11, **common)
        entry = SimpleNamespace(name=self.source.name, path=str(self.source), stat=lambda **kwargs: listing)
        state = JobState(cfg.job_state_path)
        try:
            ticks = [0, 3, 10, IDENTITY_REFRESH_SECONDS, IDENTITY_REFRESH_SECONDS + 3]
            with patch('main_window.time.monotonic', side_effect=ticks), patch(
                'main_window.os.stat', side_effect=[first, replaced],
            ) as stat, patch.object(cfg, 'save_to_docx_as_img', return_value='done') as convert:
                for _ in ticks:
                    worker._process_scan(state, [entry], input_folder, modes)
                self.assertEqual(stat.call_count, 2)
                self.assertEqual(convert.call_count, 2)
        finally:
            state.close()

    def test_valid_images_and_multipage_tiff(self):
        first = Image.new('RGB', (160, 70), 'red')
        second = Image.new('RGB', (40, 120), 'blue')
        for suffix, count in (('TIFF', 2), ('JPG', 1), ('PNG', 1), ('BMP', 1), ('WEBP', 1), ('pdf', 2)):
            with self.subTest(suffix=suffix):
                source = self.source if suffix == 'pdf' else self.incoming / f'изображение.{suffix}'
                if suffix == 'TIFF':
                    first.save(source, save_all=True, append_images=[second], compression='tiff_lzw')
                elif suffix != 'pdf':
                    first.save(source)
                result = docx.Document(self.converter.save_to_docx_as_img(source, 75))
                self.assertEqual(len(result.inline_shapes), count)
                if count == 2:
                    self.assertTrue(result.paragraphs[1].paragraph_format.page_break_before)

    def test_ocr_staging_missing_invalid_and_valid_output(self):
        cfg = self.converter
        cfg.text_output_format = 'doc'
        target = Path(cfg.output_path_text) / cfg.output_name(self.source, 'P2T')
        target.parent.mkdir()
        old = b'previous'
        target.write_bytes(old)
        document = b'{\\rtf1 Valid RTF}'

        def fake(args, stop_event):
            staged = Path(args[1])
            self.assertNotEqual(staged, self.source)
            self.assertEqual(staged.read_bytes(), self.source.read_bytes())
            output = Path(args[args.index('/out') + 1])
            self.assertNotEqual(output, target)
            report = Path(args[args.index('/report') + 1])
            if contents is not None:
                output.write_bytes(contents)
            report.write_text(
                f'<Report><Error message="Test XML"/><exportFilesInfo totalFileSize="{len(document)}"/></Report>',
                encoding='utf-16',
            )
            return ''

        with patch.object(cfg, '_run_command', side_effect=fake):
            for contents in (None, b'{\\rtf1 truncated', b'x' * len(document)):
                with self.assertRaisesRegex(ConversionError, 'Test XML'):
                    cfg.save_to_doc_as_text(self.source)
                self.assertEqual(target.read_bytes(), old)
            contents = document
            self.assertEqual(Path(cfg.save_to_doc_as_text(self.source)), target)
            self.assertEqual(target.read_bytes(), document)

    def test_ocr_defaults_to_openable_docx(self):
        cfg = self.converter

        def fake(args, stop_event):
            output = Path(args[args.index('/out') + 1])
            self.assertEqual(output.suffix, '.docx')
            document = docx.Document()
            document.add_paragraph('Recognized text')
            document.save(output)
            return ''

        with patch.object(cfg, '_run_command', side_effect=fake):
            result = cfg.save_to_doc_as_text(self.source)
        self.assertTrue(result.endswith('_text.docx'))
        self.assertEqual(docx.Document(result).paragraphs[0].text, 'Recognized text')

    def test_source_change_and_cancellation_keep_existing_result(self):
        cfg = self.converter
        result = Path(cfg.save_to_docx_as_img(self.source, 75))
        old = result.read_bytes()
        initial = file_version(self.source.stat())
        with self.source.open('ab') as source:
            source.write(b'new data')
        with self.assertRaises(SourceChanged):
            cfg.save_to_docx_as_img(self.source, 75, version=initial)
        stopped = Event()
        stopped.set()
        with self.assertRaises(ConversionCancelled):
            cfg.save_to_docx_as_img(self.source, 75, stopped)
        self.assertEqual(result.read_bytes(), old)

    def test_heif_without_decoder_and_with_normalized_tiff(self):
        source = self.incoming / 'scan.heic'
        source.write_bytes(b'HEIC placeholder for command fixture')
        cfg = self.converter
        with self.assertRaises(PermanentConversionError):
            cfg.save_to_docx_as_img(source, 75)
        cfg.imagemagick_path = sys.executable

        def fake(args, stop_event):
            self.assertTrue(args[1].startswith('heic:'))
            Image.new('RGB', (160, 70), 'red').save(args[-1])

        with patch.object(cfg, '_run_command', side_effect=fake):
            result = cfg.save_to_docx_as_img(source, 75)
        self.assertEqual(len(docx.Document(result).inline_shapes), 1)

    def test_password_protected_pdf(self):
        encrypted = self.incoming / 'protected.pdf'
        with fitz.open() as pdf:
            pdf.new_page()
            pdf.save(str(encrypted), encryption=fitz.PDF_ENCRYPT_AES_256,
                     owner_pw='owner', user_pw='secret')
        for convert in (self.converter.save_to_doc_as_text,
                        lambda path: self.converter.save_to_docx_as_img(path, 75)):
            with self.assertRaises(PermanentConversionError):
                convert(encrypted)

    def test_command_output_timeout_and_cancel(self):
        cfg = self.converter
        cfg.finecmd_timeout = 4
        noisy = [sys.executable, '-c', "import sys; sys.stdout.write('x' * 2000000 + 'tail')"]
        self.assertTrue(cfg._run_command(noisy, None).endswith('tail'))
        sleeping = [sys.executable, '-c', 'import time; time.sleep(10)']
        cfg.finecmd_timeout = 0.3
        with self.assertRaises(ConversionError):
            cfg._run_command(sleeping, None)
        cfg.finecmd_timeout = 4
        stopped = Event()
        timer = Timer(0.1, stopped.set)
        timer.start()
        try:
            with self.assertRaises(ConversionCancelled):
                cfg._run_command(sleeping, stopped)
        finally:
            timer.join()

    def test_async_stop_and_restart_with_two_workers(self):
        os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
        app = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
        window = QtWidgets.QMainWindow()
        ui = Ui_MainWindow()
        other = self.root / 'second-input'
        other.mkdir()
        self.converter.cfg['input_folder_img'] = str(other)
        self.converter._apply_config_values()
        ui.setupUi(window, self.converter)
        for _ in range(2):
            ui.start_worker_scan()
            self.assertEqual(len(ui._workers), 2)
            self.assertFalse(ui.pushButton_save.isEnabled())
            ui.pushButton_stop.click()
            deadline = time.monotonic() + 3
            while ui._workers and time.monotonic() < deadline:
                app.processEvents(QtCore.QEventLoop.AllEvents, 25)
                time.sleep(0.01)
            self.assertFalse(ui._workers)
            self.assertTrue(ui.pushButton_start.isEnabled())


if __name__ == '__main__':
    unittest.main()
