# -*- coding: utf-8 -*-
import os
import sys
import threading
import time
import traceback
from contextlib import closing

from PyQt5 import QtCore, QtGui, QtWidgets
from PyQt5.QtCore import QObject, QThread, pyqtSignal

from job_state import ConversionReceipt, JobState, canonical_path, file_version
from main_functions import (
    ConversionCancelled, PermanentConversionError, SourceChanged, ctime, main_agregator,
)
from retention import CLEANUP_INTERVAL, Retention

IDENTITY_REFRESH_SECONDS = 60


class Worker(QObject):
    add_string_to_log = pyqtSignal(str)
    finished = pyqtSignal()

    def __init__(self, agregator, worker_type, remove_old_notices=False):
        super().__init__()
        self.tagregator = agregator
        self.worker_type = worker_type
        self.remove_old_notices = remove_old_notices
        self._stop_event = threading.Event()
        self._observed = {}
        self._refresh_identity_at = 0
        self._terminal = {}
        self._directory_error = None

    def stop(self):
        self._stop_event.set()

    def _modes(self):
        cfg = self.tagregator
        modes = []
        if cfg.toText and self.worker_type in ('both', 'txt', 'cleanup'):
            modes.append(('P2T', cfg.input_path_txt, cfg.output_path_text,
                          cfg.toTextPrefix if cfg.toTextUsePrefix else '', cfg.is_supported_ocr_file))
        if cfg.toImg and self.worker_type in ('both', 'img', 'cleanup'):
            modes.append(('P2I', cfg.input_path_img, cfg.output_path_img,
                          cfg.toImgPrefix if cfg.toImgUsePrefix else '', cfg.is_supported_image_doc_file))
        return modes

    def _log(self, message):
        self.add_string_to_log.emit(f'{ctime()} - {message}')

    def _scan(self, folder):
        try:
            with os.scandir(folder) as entries:
                files = list(entries)
        except OSError as exc:
            message = str(exc)
            if self._directory_error != message:
                self._log(f'Папка сканирования недоступна: {message}')
                self.tagregator.logger.warning('Папка %s недоступна: %s', folder, message)
            self._directory_error = message
            self._observed.clear()
            return None

        if self._directory_error is not None:
            self._log(f'Доступ к папке восстановлен: {folder}')
            self._directory_error = None
        return files

    def _process_job(self, state, key, version, path):
        if self._terminal.get(key) == version:
            return
        mode = key[2]
        status, attempts, retry_at = state.get(key, version) or ('pending', 0, 0)
        if status in ('done', 'failed'):
            self._terminal[key] = version
            return
        cfg = self.tagregator
        if status == 'running' and attempts >= cfg.max_attempts:
            error = 'Обработка прервана после исчерпания числа попыток'
            state.save(key, version, 'failed', attempts, error=error)
            self._terminal[key] = version
            self._log(f'{mode} завершилась с ошибкой: {path}. {error}')
            return
        if time.time() < retry_at:
            return

        delay = min(3600, cfg.retry_delay * 2 ** attempts)
        state.save(key, version, 'running', attempts + 1, time.time() + delay)
        self._log(f'Начата обработка {mode}: {path}')
        receipt = ConversionReceipt()
        try:
            if mode == 'P2T':
                output = cfg.save_to_doc_as_text(path, self._stop_event, version, receipt)
            else:
                output = cfg.save_to_docx_as_img(path, cfg.dpi, self._stop_event, version, receipt)
        except ConversionCancelled:
            state.save(key, version, 'pending', attempts)
            return
        except SourceChanged:
            state.save(key, version, 'pending', attempts)
            self._observed.pop(path, None)
            self._log(f'Исходный файл изменился, ожидается стабильная версия: {path}')
        except Exception as exc:
            attempts += 1
            error = str(exc) or type(exc).__name__
            short_error = ' '.join(error.split())[:350]
            cfg.logger.exception('Ошибка %s, попытка %d, файл %s', mode, attempts, path)
            if isinstance(exc, PermanentConversionError) or attempts >= cfg.max_attempts:
                state.save(key, version, 'failed', attempts, error=error)
                self._terminal[key] = version
                self._log(f'{mode} завершилась с ошибкой: {path}. {short_error}')
            else:
                state.save(key, version, 'retry', attempts, time.time() + delay, error)
                self._log(f'Ошибка {mode}: {path}. {short_error}. Повтор через {delay} сек.')
        else:
            state.complete(key, version, attempts + 1, receipt, time.time())
            self._terminal[key] = version
            self._log(f'{mode} завершена: {output}')

    def _process_scan(self, state, entries, input_key, modes):
        now = time.monotonic()
        refresh_identity = now >= self._refresh_identity_at
        if refresh_identity:
            self._refresh_identity_at = now + IDENTITY_REFRESH_SECONDS
        filenames = {entry.path for entry in entries}
        self._observed = {path: value for path, value in self._observed.items() if path in filenames}
        present_keys = {os.path.normcase(os.path.join(input_key, entry.name)) for entry in entries}
        self._terminal = {key: value for key, value in self._terminal.items() if key[0] in present_keys}
        for entry in entries:
            if self._stop_event.is_set():
                break
            if entry.name.startswith(('.', '~$')):
                continue
            eligible = [(mode, target) for mode, target, prefix, supports in modes
                        if entry.name.startswith(prefix) and supports(entry.name)]
            if not eligible:
                continue
            observed = self._observed.get(entry.path)
            try:
                # Windows can get these from the directory listing, but omits the file identifier.
                listed_version = file_version(entry.stat(follow_symlinks=False))
                if listed_version is None:
                    self._observed.pop(entry.path, None)
                    continue
                if refresh_identity or observed is None or observed[0] != listed_version:
                    version = file_version(os.stat(entry.path, follow_symlinks=False))
                else:
                    version = observed[1]
            except OSError:
                self._observed.pop(entry.path, None)
                continue
            if version is None:
                self._observed.pop(entry.path, None)
                continue

            if observed is None or observed[1] != version:
                self._observed[entry.path] = (listed_version, version, now)
                continue
            if observed[0] != listed_version:
                self._observed[entry.path] = (listed_version, version, observed[2])
            if now - observed[2] < self.tagregator.file_stable_seconds:
                continue
            source_key = os.path.normcase(os.path.join(input_key, entry.name))
            for mode, target in eligible:
                if self._stop_event.is_set() or entry.path not in self._observed:
                    break
                output_key = os.path.normcase(os.path.join(target, self.tagregator.output_name(entry.name, mode)))
                self._process_job(state, (source_key, output_key, mode), version, entry.path)

    @QtCore.pyqtSlot()
    def run(self):
        self._log(f'Сканирование запущено: {self.worker_type}')
        try:
            modes = self._modes()
            with closing(JobState(self.tagregator.job_state_path)) as state:
                if self.worker_type == 'cleanup':
                    retention = Retention(self.tagregator, modes, self._stop_event, self._log)
                    while not self._stop_event.is_set():
                        retention.run_once(state)
                        self._stop_event.wait(CLEANUP_INTERVAL)
                else:
                    if self.remove_old_notices:
                        Retention(self.tagregator, modes, self._stop_event, self._log).sync_notices(state)
                    self._watch_directory(state, modes)
        except Exception:
            self.tagregator.logger.exception('Критическая ошибка потока %s', self.worker_type)
            self._log(f'Критическая ошибка потока:\n{traceback.format_exc()}')
        finally:
            self._log(f'Сканирование остановлено: {self.worker_type}')
            self.finished.emit()

    def _watch_directory(self, state, modes):
        folder = modes[0][1]
        input_key = canonical_path(folder)
        destinations = [(mode, canonical_path(target), prefix, supports)
                        for mode, _, target, prefix, supports in modes]
        while not self._stop_event.is_set():
            entries = self._scan(folder)
            if entries is not None:
                self._process_scan(state, entries, input_key, destinations)
            delay = self.tagregator.delay if entries is not None else max(self.tagregator.delay, 5)
            self._stop_event.wait(delay)


class Ui_MainWindow(QObject):
    def setupUi(self, MainWindow, agregator):
        self.mw = MainWindow
        self.agregator = agregator
        self._workers = {}
        self._quitting = False

        MainWindow.setFixedSize(335, 480)
        MainWindow.setWindowIcon(QtGui.QIcon(agregator.icon))
        self.tray = QtWidgets.QSystemTrayIcon(MainWindow)
        self.tray.setIcon(QtGui.QIcon(agregator.icon))
        self.tray.setVisible(True)
        show_action = QtWidgets.QAction('Показать', MainWindow)
        quit_action = QtWidgets.QAction('Выйти', MainWindow)
        hide_action = QtWidgets.QAction('Скрыть', MainWindow)
        show_action.triggered.connect(MainWindow.show)
        hide_action.triggered.connect(MainWindow.hide)
        quit_action.triggered.connect(self.shutdown_and_quit)
        tray_menu = QtWidgets.QMenu()
        tray_menu.addAction(show_action)
        tray_menu.addAction(hide_action)
        tray_menu.addAction(quit_action)
        self.tray.setContextMenu(tray_menu)

        def tray_icon_activated(reason):
            if reason == QtWidgets.QSystemTrayIcon.Trigger:
                tray_menu.exec_(QtGui.QCursor.pos())

        self.tray.activated.connect(tray_icon_activated)
        self.mw.setWindowFlags(QtCore.Qt.Tool)
        self.centralwidget = QtWidgets.QWidget(MainWindow)
        font = QtGui.QFont()
        font.setPointSize(10)
        self.tabWidget = QtWidgets.QTabWidget(self.mw)
        self.tabWidget.setGeometry(QtCore.QRect(5, 5, 325, 235))
        self.textTab = QtWidgets.QWidget()
        self.tabWidget.addTab(self.textTab, 'В текст')
        self.imgTab = QtWidgets.QWidget()
        self.checkBox_to_text = QtWidgets.QCheckBox(self.textTab)
        self.checkBox_to_text.setGeometry(QtCore.QRect(10, 5, 221, 20))
        self.checkBox_to_text.setFont(font)
        self.checkBox_to_text.setChecked(agregator.toText)
        self.label_import_txt = QtWidgets.QLabel(self.textTab)
        self.label_import_txt.setGeometry(QtCore.QRect(10, 25, 211, 20))
        self.label_import_txt.setFont(font)
        self.lineEdit_import_path_text = QtWidgets.QLineEdit(self.textTab)
        self.lineEdit_import_path_text.setGeometry(QtCore.QRect(10, 45, 275, 20))
        self.lineEdit_import_path_text.setText(agregator.input_path_txt)
        self.toolButton_choose_import_path_text = QtWidgets.QToolButton(self.textTab)
        self.toolButton_choose_import_path_text.setGeometry(QtCore.QRect(290, 45, 20, 20))
        self.toolButton_choose_import_path_text.clicked.connect(lambda: self.openFolderNameDialog(self.lineEdit_import_path_text))
        self.label_export_text = QtWidgets.QLabel(self.textTab)
        self.label_export_text.setGeometry(QtCore.QRect(10, 70, 280, 20))
        self.label_export_text.setFont(font)
        self.lineEdit_export_text_path = QtWidgets.QLineEdit(self.textTab)
        self.lineEdit_export_text_path.setGeometry(QtCore.QRect(10, 90, 275, 20))
        self.lineEdit_export_text_path.setText(agregator.output_path_text)
        self.toolButton_choose_export_text_path = QtWidgets.QToolButton(self.textTab)
        self.toolButton_choose_export_text_path.setGeometry(QtCore.QRect(290, 90, 20, 20))
        self.toolButton_choose_export_text_path.clicked.connect(lambda: self.openFolderNameDialog(self.lineEdit_export_text_path))
        self.checkBox_to_text_use_prefix = QtWidgets.QCheckBox(self.textTab)
        self.checkBox_to_text_use_prefix.setGeometry(QtCore.QRect(10, 120, 221, 20))
        self.checkBox_to_text_use_prefix.setFont(font)
        self.checkBox_to_text_use_prefix.setChecked(agregator.toTextUsePrefix)
        self.lineEdit_text_prefix = QtWidgets.QLineEdit(self.textTab)
        self.lineEdit_text_prefix.setGeometry(QtCore.QRect(10, 140, 275, 20))
        self.lineEdit_text_prefix.setText(agregator.toTextPrefix)
        self.label_finecmd_path = QtWidgets.QLabel(self.textTab)
        self.label_finecmd_path.setGeometry(QtCore.QRect(10, 165, 281, 21))
        self.label_finecmd_path.setFont(font)
        self.lineEdit_finecmd_path = QtWidgets.QLineEdit(self.textTab)
        self.lineEdit_finecmd_path.setGeometry(QtCore.QRect(10, 185, 275, 20))
        self.lineEdit_finecmd_path.setText(agregator.finecmd_path)
        self.toolButton_choose_finecmd_path = QtWidgets.QToolButton(self.textTab)
        self.toolButton_choose_finecmd_path.setGeometry(QtCore.QRect(290, 185, 20, 20))
        self.toolButton_choose_finecmd_path.clicked.connect(lambda: self.openFileNameDialog(self.lineEdit_finecmd_path))

        self.tabWidget.addTab(self.imgTab, 'В изображения')
        self.checkBox_to_wordImages = QtWidgets.QCheckBox(self.imgTab)
        self.checkBox_to_wordImages.setGeometry(QtCore.QRect(10, 5, 241, 20))
        self.checkBox_to_wordImages.setFont(font)
        self.checkBox_to_wordImages.setChecked(agregator.toImg)
        self.label_import_img = QtWidgets.QLabel(self.imgTab)
        self.label_import_img.setGeometry(QtCore.QRect(10, 25, 211, 20))
        self.label_import_img.setFont(font)
        self.lineEdit_import_path_img = QtWidgets.QLineEdit(self.imgTab)
        self.lineEdit_import_path_img.setGeometry(QtCore.QRect(10, 45, 275, 20))
        self.lineEdit_import_path_img.setText(agregator.input_path_img)
        self.toolButton_choose_import_path_img = QtWidgets.QToolButton(self.imgTab)
        self.toolButton_choose_import_path_img.setGeometry(QtCore.QRect(290, 45, 20, 20))
        self.toolButton_choose_import_path_img.clicked.connect(lambda: self.openFolderNameDialog(self.lineEdit_import_path_img))
        self.label_export_img = QtWidgets.QLabel(self.imgTab)
        self.label_export_img.setGeometry(QtCore.QRect(10, 70, 281, 21))
        self.label_export_img.setFont(font)
        self.lineEdit_export_img_path = QtWidgets.QLineEdit(self.imgTab)
        self.lineEdit_export_img_path.setGeometry(QtCore.QRect(10, 90, 275, 20))
        self.lineEdit_export_img_path.setText(agregator.output_path_img)
        self.toolButton_choose_export_img_path = QtWidgets.QToolButton(self.imgTab)
        self.toolButton_choose_export_img_path.setGeometry(QtCore.QRect(290, 90, 20, 20))
        self.toolButton_choose_export_img_path.clicked.connect(lambda: self.openFolderNameDialog(self.lineEdit_export_img_path))
        self.checkBox_to_img_use_prefix = QtWidgets.QCheckBox(self.imgTab)
        self.checkBox_to_img_use_prefix.setGeometry(QtCore.QRect(10, 120, 221, 20))
        self.checkBox_to_img_use_prefix.setFont(font)
        self.checkBox_to_img_use_prefix.setChecked(agregator.toImgUsePrefix)
        self.lineEdit_img_prefix = QtWidgets.QLineEdit(self.imgTab)
        self.lineEdit_img_prefix.setGeometry(QtCore.QRect(10, 140, 275, 20))
        self.lineEdit_img_prefix.setText(agregator.toImgPrefix)
        self.label_dpi = QtWidgets.QLabel(self.imgTab)
        self.label_dpi.setGeometry(QtCore.QRect(10, 180, 281, 21))
        self.label_dpi.setFont(font)
        self.spinBox_dpi = QtWidgets.QSpinBox(self.imgTab)
        self.spinBox_dpi.setGeometry(QtCore.QRect(215, 180, 101, 20))
        self.spinBox_dpi.setMinimum(75)
        self.spinBox_dpi.setMaximum(600)
        self.spinBox_dpi.setSingleStep(75)
        self.spinBox_dpi.setValue(agregator.dpi)
        self._setup_cleanup_tab(font)
        self.label_delay = QtWidgets.QLabel(self.centralwidget)
        self.label_delay.setGeometry(QtCore.QRect(10, 245, 211, 21))
        self.label_delay.setFont(font)
        self.spinBox_period = QtWidgets.QSpinBox(self.centralwidget)
        self.spinBox_period.setGeometry(QtCore.QRect(230, 245, 91, 20))
        self.spinBox_period.setMinimum(1)
        self.spinBox_period.setValue(agregator.delay)

        self.pushButton_start = QtWidgets.QPushButton(self.centralwidget)
        self.pushButton_start.setGeometry(QtCore.QRect(10, 270, 71, 31))
        self.pushButton_start.setFont(font)
        self.pushButton_start.clicked.connect(self.start_worker_scan)
        self.pushButton_stop = QtWidgets.QPushButton(self.centralwidget)
        self.pushButton_stop.setGeometry(QtCore.QRect(90, 270, 81, 31))
        self.pushButton_stop.setFont(font)
        self.pushButton_stop.clicked.connect(self.stop_worker_scan)
        self.pushButton_stop.setDisabled(True)
        self.pushButton_save = QtWidgets.QPushButton(self.centralwidget)
        self.pushButton_save.setGeometry(QtCore.QRect(180, 270, 141, 31))
        self.pushButton_save.setFont(font)
        self.pushButton_save.clicked.connect(lambda: self.apply_settings())

        self.plainTextEdit_logger = QtWidgets.QPlainTextEdit(self.centralwidget)
        self.plainTextEdit_logger.setGeometry(QtCore.QRect(5, 310, 320, 148))
        self.plainTextEdit_logger.setReadOnly(True)
        self.plainTextEdit_logger.document().setMaximumBlockCount(2000)
        self.plainTextEdit_logger.appendPlainText('Утилита мониторинга папки и конвертации через FineReader.')
        self.plainTextEdit_logger.appendPlainText('Диагностический лог: converter.log')
        self.statusBar = QtWidgets.QStatusBar(MainWindow)
        self.statusBar.setFont(font)
        self.statusBar.setSizeGripEnabled(False)
        self.statusBar.showMessage('Сканирование не запущено.')
        MainWindow.setCentralWidget(self.centralwidget)
        MainWindow.setStatusBar(self.statusBar)
        self.retranslateUi(MainWindow)
        QtCore.QMetaObject.connectSlotsByName(MainWindow)

    def _setup_cleanup_tab(self, font):
        cfg = self.agregator
        tab = QtWidgets.QWidget()
        tab.setFont(font)
        form = QtWidgets.QFormLayout(tab)
        self.cleanup_pdf = QtWidgets.QCheckBox('Удалять обработанные PDF')
        self.cleanup_word = QtWidgets.QCheckBox('Удалять созданные файлы Word')
        self.cleanup_pdf_days = QtWidgets.QSpinBox()
        self.cleanup_word_days = QtWidgets.QSpinBox()
        for checkbox, spinbox, enabled, days in (
            (self.cleanup_pdf, self.cleanup_pdf_days, cfg.cleanup_pdf, cfg.cleanup_pdf_days),
            (self.cleanup_word, self.cleanup_word_days, cfg.cleanup_word, cfg.cleanup_word_days),
        ):
            checkbox.setChecked(enabled)
            spinbox.setRange(1, 3650)
            spinbox.setValue(days)
            spinbox.setEnabled(enabled)
            checkbox.toggled.connect(spinbox.setEnabled)
            form.addRow(checkbox)
            form.addRow('Хранить, дней', spinbox)
        details = QtWidgets.QLabel(
            'Используются папки из вкладок конвертации. Срок считается от успешной '
            'обработки PDF или создания Word. Очистка работает после запуска мониторинга.'
        )
        details.setWordWrap(True)
        form.addRow(details)
        self.tabWidget.addTab(tab, 'Очистка')

    def retranslateUi(self, MainWindow):
        _translate = QtCore.QCoreApplication.translate
        MainWindow.setWindowTitle(_translate('MainWindow', 'PDFtoWORD'))
        self.label_import_txt.setText(_translate('MainWindow', 'Введите путь для импорта сканов'))
        self.label_import_img.setText(_translate('MainWindow', 'Введите путь для импорта сканов'))
        self.label_export_text.setText(_translate('MainWindow', 'Папка экспорта в Word (FineReader)'))
        self.label_delay.setText(_translate('MainWindow', 'Периодичность сканирования, сек:'))
        self.toolButton_choose_import_path_text.setText(_translate('MainWindow', '...'))
        self.toolButton_choose_export_text_path.setText(_translate('MainWindow', '...'))
        self.toolButton_choose_import_path_img.setText(_translate('MainWindow', '...'))
        self.toolButton_choose_export_img_path.setText(_translate('MainWindow', '...'))
        self.checkBox_to_text.setText(_translate('MainWindow', 'Сохранять как текст (FineReader)'))
        self.checkBox_to_text_use_prefix.setText(_translate('MainWindow', 'Реагировать только на префикс'))
        self.checkBox_to_img_use_prefix.setText(_translate('MainWindow', 'Реагировать только на префикс'))
        self.checkBox_to_wordImages.setText(_translate('MainWindow', 'Сохранять как изображения в word'))
        self.label_export_img.setText(_translate('MainWindow', 'Введите путь для экспорта в .docx'))
        self.toolButton_choose_finecmd_path.setText(_translate('MainWindow', '...'))
        self.label_finecmd_path.setText(_translate('MainWindow', 'Путь к FineCmd.exe / FineReaderOCR.exe'))
        self.label_dpi.setText(_translate('MainWindow', 'DPI растеризации изображений:'))
        self.pushButton_start.setText(_translate('MainWindow', 'Запустить'))
        self.pushButton_stop.setText(_translate('MainWindow', 'Остановить'))
        self.pushButton_save.setText(_translate('MainWindow', 'Сохранить параметры'))

    def openFileNameDialog(self, lineEdit):
        filepath = QtWidgets.QFileDialog.getOpenFileName(
            self.mw, 'Укажите путь к FineCmd.exe или FineReaderOCR.exe', '', 'Программы (*.exe)'
        )
        if filepath and filepath[0]:
            lineEdit.setText(filepath[0])

    def openFolderNameDialog(self, lineEdit):
        folderpath = QtWidgets.QFileDialog.getExistingDirectory(self.mw, 'Укажите путь')
        if folderpath:
            lineEdit.setText(folderpath)

    def _create_worker(self, worker_type):
        thread = QThread(self.mw)
        cfg = self.agregator
        remove_old_notices = not self._workers and not (cfg.cleanup_pdf or cfg.cleanup_word)
        worker = Worker(cfg, worker_type, remove_old_notices)
        worker.moveToThread(thread)
        worker.add_string_to_log.connect(self.addLogRow)
        worker.finished.connect(thread.quit, QtCore.Qt.DirectConnection)
        thread.finished.connect(worker.deleteLater)
        thread.started.connect(worker.run)
        thread.finished.connect(self._on_thread_finished)
        self._workers[thread] = worker
        thread.start()

    def start_worker_scan(self):
        if self._workers or self._quitting:
            return
        if not self.apply_settings(show_success=False):
            return

        errors = self.agregator.validate_runtime_paths()
        if errors:
            for error in errors:
                self.addLogRow(f'{ctime()} - {error}')
            self.statusBar.showMessage('Ошибка настроек')
            return
        cfg = self.agregator
        cleanup_enabled = cfg.cleanup_pdf or cfg.cleanup_word
        if not (cfg.toText or cfg.toImg or cleanup_enabled):
            self.addLogRow('Включите конвертацию или очистку.')
            return

        if cfg.same_input_paths and (cfg.toText or cfg.toImg):
            self._create_worker('both')
        else:
            if cfg.toText:
                self._create_worker('txt')
            if cfg.toImg:
                self._create_worker('img')
        if cleanup_enabled:
            self._create_worker('cleanup')

        self.pushButton_stop.setDisabled(False)
        self.pushButton_start.setDisabled(True)
        self.pushButton_save.setDisabled(True)
        self.statusBar.showMessage('Сканирование запущено')

    def addLogRow(self, string):
        self.plainTextEdit_logger.appendPlainText(string)

    @QtCore.pyqtSlot()
    def stop_worker_scan(self):
        for worker in self._workers.values():
            worker.stop()
        if self._workers:
            self.pushButton_stop.setDisabled(True)
            self.statusBar.showMessage('Сканирование останавливается…')

    @QtCore.pyqtSlot()
    def _on_thread_finished(self):
        thread = self.sender()
        self._workers.pop(thread, None)
        thread.deleteLater()
        if not self._workers:
            if self._quitting:
                QtWidgets.QApplication.quit()
            else:
                self._set_stopped_ui()

    def _set_stopped_ui(self):
        self.statusBar.showMessage('Сканирование не запущено')
        self.pushButton_start.setDisabled(False)
        self.pushButton_stop.setDisabled(True)
        self.pushButton_save.setDisabled(False)

    @QtCore.pyqtSlot()
    def shutdown_and_quit(self):
        self._quitting = True
        self.stop_worker_scan()
        if not self._workers:
            QtWidgets.QApplication.quit()

    def apply_settings(self, show_success=True):
        if self._workers:
            return False
        input_txt = self.lineEdit_import_path_text.text().strip()
        input_img = self.lineEdit_import_path_img.text().strip()
        output_txt = self.lineEdit_export_text_path.text().strip()
        output_img = self.lineEdit_export_img_path.text().strip()
        active = []
        if self.checkBox_to_text.isChecked():
            active.append((input_txt, output_txt))
        if self.checkBox_to_wordImages.isChecked():
            active.append((input_img, output_img))
        if any(not source or not target for source, target in active):
            self.addLogRow('Укажите папки импорта и экспорта для включённых режимов.')
            return False
        inputs = {canonical_path(source) for source, _ in active}
        outputs = {canonical_path(target) for _, target in active}
        if inputs & outputs:
            self.addLogRow('Пути входов и выходов не могут совпадать, настройки не были сохранены.')
            return False

        previous = self.agregator.cfg
        cfg = previous.copy()
        cfg['finecmd_path'] = self.lineEdit_finecmd_path.text().strip()
        cfg['input_folder_txt'] = input_txt
        cfg['input_folder_img'] = input_img
        cfg['export_wordtext_folder'] = output_txt
        cfg['export_wordimages_folder'] = output_img
        cfg['delay'] = self.spinBox_period.value()
        cfg['toText'] = self.checkBox_to_text.isChecked()
        cfg['toImg'] = self.checkBox_to_wordImages.isChecked()
        cfg['toTextUsePrefix'] = self.checkBox_to_text_use_prefix.isChecked()
        cfg['toImgUsePrefix'] = self.checkBox_to_img_use_prefix.isChecked()
        cfg['toTextPrefix'] = self.lineEdit_text_prefix.text()
        cfg['toImgPrefix'] = self.lineEdit_img_prefix.text()
        cfg['dpi'] = self.spinBox_dpi.value()
        cfg['cleanup_pdf'] = self.cleanup_pdf.isChecked()
        cfg['cleanup_pdf_days'] = self.cleanup_pdf_days.value()
        cfg['cleanup_word'] = self.cleanup_word.isChecked()
        cfg['cleanup_word_days'] = self.cleanup_word_days.value()
        try:
            self.agregator.cfg = cfg
            self.agregator.write_config_to_file()
        except Exception as exc:
            self.agregator.cfg = previous
            self.addLogRow(f'Ошибка сохранения настроек: {exc}')
            self.agregator.logger.exception('Ошибка сохранения настроек')
            return False
        self.agregator._apply_config_values()
        if show_success:
            self.addLogRow('Настройки были сохранены')
        return True


def install_exception_hook(agregator):
    def exception_hook(exc_type, exc_value, exc_traceback):
        text = ''.join(traceback.format_exception(exc_type, exc_value, exc_traceback))
        agregator.logger.critical('Необработанное исключение UI:\n%s', text)
        try:
            QtWidgets.QMessageBox.critical(None, 'Ошибка приложения', f'Произошла необработанная ошибка.\nПодробности записаны в converter.log.\n\n{exc_value}')
        except Exception:
            pass
    sys.excepthook = exception_hook


if __name__ == '__main__':
    app = QtWidgets.QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    home = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
    lock = QtCore.QLockFile(os.path.join(home, 'converter.lock'))
    lock.setStaleLockTime(0)
    if not lock.tryLock(0):
        QtWidgets.QMessageBox.warning(None, 'PDFtoWORD', 'Программа уже запущена или папка недоступна для записи.')
        sys.exit(1)
    agregator = main_agregator()
    install_exception_hook(agregator)
    if '-retry_failed' in sys.argv:
        with closing(JobState(agregator.job_state_path)) as state:
            state.reset_failures()
    window = QtWidgets.QMainWindow()
    ui = Ui_MainWindow()
    ui.setupUi(window, agregator)
    app.aboutToQuit.connect(ui.stop_worker_scan)

    if '-start_scan' in sys.argv:
        ui.start_worker_scan()
        if ui._workers:
            ui.tray.showMessage('PDF2WORD', 'Сканирование запущено', QtWidgets.QSystemTrayIcon.Information, 100)
    if not ui._workers:
        window.show()

    sys.exit(app.exec_())
