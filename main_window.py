# -*- coding: utf-8 -*-
import os
import sys
import threading
import time
import traceback

from PyQt5 import QtCore, QtGui, QtWidgets
from PyQt5.QtCore import QObject, QThread, pyqtSignal

from main_functions import ConversionCancelled, ConversionError, ctime, main_agregator


class Worker(QObject):
    add_string_to_log = pyqtSignal(str)
    finished = pyqtSignal()

    def __init__(self, agregator, worker_type):
        super().__init__()
        self.tagregator = agregator
        self.worker_type = worker_type
        self._stop_event = threading.Event()
        self._known_files = set()
        self._pending = {}
        self._last_retry = {}

    def stop(self):
        self._stop_event.set()

    def _input_path(self):
        if self.worker_type == 'both':
            return self.tagregator.input_path_txt if self.tagregator.toText else self.tagregator.input_path_img
        if self.worker_type == 'img':
            return self.tagregator.input_path_img
        return self.tagregator.input_path_txt

    @staticmethod
    def _safe_listdir(path):
        try:
            return set(os.listdir(path)), None
        except OSError as exc:
            return set(), exc

    def _wait_or_stop(self, seconds):
        return self._stop_event.wait(max(0.1, float(seconds)))

    def _file_is_stable(self, filepath):
        try:
            stat = os.stat(filepath)
        except OSError:
            return False

        signature = (stat.st_size, stat.st_mtime_ns)
        now = time.monotonic()
        previous = self._pending.get(filepath)
        if previous is None or previous[0] != signature:
            self._pending[filepath] = (signature, now)
            return False
        return now - previous[1] >= self.tagregator.file_stable_seconds

    def _eligible_by_prefix(self, filename, mode):
        if mode == 'txt':
            return (not self.tagregator.toTextUsePrefix) or filename.startswith(self.tagregator.toTextPrefix)
        return (not self.tagregator.toImgUsePrefix) or filename.startswith(self.tagregator.toImgPrefix)

    def _process_file(self, filepath, filename, work_counter):
        completed_any = False

        if self.tagregator.toText and self.worker_type in ('both', 'txt') and self._eligible_by_prefix(filename, 'txt'):
            if self.tagregator.is_supported_ocr_file(filepath):
                self.add_string_to_log.emit(f'{ctime()} - Начата процедура P2T для {filepath}')
                out = self.tagregator.save_to_doc_as_text(filepath, self._stop_event)
                self.add_string_to_log.emit(f'№{work_counter}. {ctime()} - P2T завершена: {out}')
                work_counter += 1
                completed_any = True
            else:
                self.add_string_to_log.emit(f'{ctime()} - P2T пропущен неподдерживаемый формат: {filepath}')

        if self.tagregator.toImg and self.worker_type in ('both', 'img') and self._eligible_by_prefix(filename, 'img'):
            if self.tagregator.is_supported_image_doc_file(filepath):
                self.add_string_to_log.emit(f'{ctime()} - Начата процедура P2I для {filepath}')
                out = self.tagregator.save_to_docx_as_img(filepath, self.tagregator.dpi, self._stop_event)
                self.add_string_to_log.emit(f'№{work_counter}. {ctime()} - P2I завершена: {out}')
                work_counter += 1
                completed_any = True
            else:
                self.add_string_to_log.emit(f'{ctime()} - P2I пропущен: режим поддерживает только PDF: {filepath}')

        return completed_any, work_counter

    @QtCore.pyqtSlot()
    def run(self):
        input_path = self._input_path()
        files, error = self._safe_listdir(input_path)
        if error:
            self.add_string_to_log.emit(f'{ctime()} - Папка сканирования недоступна: {error}')
        self._known_files = files
        self.add_string_to_log.emit(f'{ctime()} - Сканирование запущено: {self.worker_type}')
        work_counter = 1

        try:
            while not self._stop_event.is_set():
                files, error = self._safe_listdir(input_path)
                if error:
                    self.add_string_to_log.emit(f'{ctime()} - Ошибка доступа к папке {input_path}: {error}')
                    if self._wait_or_stop(max(self.tagregator.delay, 5)):
                        break
                    continue

                new_files = files - self._known_files
                for name in new_files:
                    self._pending.setdefault(os.path.join(input_path, name), (None, time.monotonic()))
                self._known_files = files

                for filepath in list(self._pending):
                    if self._stop_event.is_set():
                        break
                    if not os.path.isfile(filepath):
                        self._pending.pop(filepath, None)
                        self._last_retry.pop(filepath, None)
                        continue
                    if not self._file_is_stable(filepath):
                        continue

                    last_retry = self._last_retry.get(filepath, 0)
                    if time.monotonic() - last_retry < self.tagregator.retry_delay:
                        continue

                    filename = os.path.basename(filepath)
                    try:
                        completed, work_counter = self._process_file(filepath, filename, work_counter)
                        # Даже если файл не подходит выбранному режиму/префиксу, повторно его гонять не нужно.
                        self._pending.pop(filepath, None)
                        self._last_retry.pop(filepath, None)
                        if not completed:
                            self.tagregator.logger.info('Файл пропущен согласно настройкам: %s', filepath)
                    except ConversionCancelled:
                        self._pending.pop(filepath, None)
                        break
                    except (ConversionError, OSError, ValueError) as exc:
                        self._last_retry[filepath] = time.monotonic()
                        self.add_string_to_log.emit(
                            f'{ctime()} - Ошибка обработки {filepath}: {exc}. Повтор через {self.tagregator.retry_delay} сек.'
                        )
                        self.tagregator.logger.exception('Ошибка обработки %s', filepath)
                    except Exception as exc:
                        self._last_retry[filepath] = time.monotonic()
                        self.add_string_to_log.emit(
                            f'{ctime()} - Непредвиденная ошибка {filepath}: {exc}. Файл останется в очереди.'
                        )
                        self.tagregator.logger.exception('Непредвиденная ошибка worker для %s', filepath)

                if self._wait_or_stop(self.tagregator.delay):
                    break
        except Exception:
            self.tagregator.logger.exception('Критическая ошибка потока %s', self.worker_type)
            self.add_string_to_log.emit(f'{ctime()} - Критическая ошибка потока:\n{traceback.format_exc()}')
        finally:
            self.add_string_to_log.emit(f'{ctime()} - Сканирование остановлено: {self.worker_type}')
            self.finished.emit()


class Ui_MainWindow(object):
    def setupUi(self, MainWindow, agregator):
        self.mw = MainWindow
        self.agregator = agregator
        self._workers = []
        self._threads = []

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
        self.pushButton_save.clicked.connect(self.apply_settings)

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

    def retranslateUi(self, MainWindow):
        _translate = QtCore.QCoreApplication.translate
        MainWindow.setWindowTitle(_translate('MainWindow', 'PDFtoWORD'))
        self.label_import_txt.setText(_translate('MainWindow', 'Введите путь для импорта сканов'))
        self.label_import_img.setText(_translate('MainWindow', 'Введите путь для импорта сканов'))
        self.label_export_text.setText(_translate('MainWindow', 'Введите путь для экспорта в .doc (FineReader)'))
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
        self.label_finecmd_path.setText(_translate('MainWindow', 'Введите путь к FineCmd.exe'))
        self.label_dpi.setText(_translate('MainWindow', 'DPI растеризации изображений:'))
        self.pushButton_start.setText(_translate('MainWindow', 'Запустить'))
        self.pushButton_stop.setText(_translate('MainWindow', 'Остановить'))
        self.pushButton_save.setText(_translate('MainWindow', 'Сохранить параметры'))

    def openFileNameDialog(self, lineEdit):
        filepath = QtWidgets.QFileDialog.getOpenFileName(self.mw, 'Укажите путь до FineCmd.exe')
        if filepath and filepath[0]:
            lineEdit.setText(filepath[0])

    def openFolderNameDialog(self, lineEdit):
        folderpath = QtWidgets.QFileDialog.getExistingDirectory(self.mw, 'Укажите путь')
        if folderpath:
            lineEdit.setText(folderpath)

    def _create_worker(self, worker_type):
        thread = QThread(self.mw)
        worker = Worker(self.agregator, worker_type)
        worker.moveToThread(thread)
        worker.add_string_to_log.connect(self.addLogRow)
        worker.finished.connect(thread.quit)
        worker.finished.connect(worker.deleteLater)
        thread.finished.connect(thread.deleteLater)
        thread.started.connect(worker.run)
        thread.finished.connect(self._on_thread_finished)
        self._workers.append(worker)
        self._threads.append(thread)
        thread.start()

    def start_worker_scan(self):
        if any(thread.isRunning() for thread in self._threads):
            return
        if not self.apply_settings(show_success=False):
            return

        errors = self.agregator.validate_runtime_paths()
        if errors:
            for error in errors:
                self.addLogRow(f'{ctime()} - {error}')
            self.statusBar.showMessage('Ошибка настроек')
            return
        if not self.agregator.toText and not self.agregator.toImg:
            self.addLogRow('Не выбран ни один режим обработки.')
            return

        self._workers = []
        self._threads = []
        if self.agregator.same_input_paths:
            self._create_worker('both')
        else:
            if self.agregator.toText:
                self._create_worker('txt')
            if self.agregator.toImg:
                self._create_worker('img')

        self.pushButton_stop.setDisabled(False)
        self.pushButton_start.setDisabled(True)
        self.statusBar.showMessage('Сканирование запущено')

    def addLogRow(self, string):
        self.plainTextEdit_logger.appendPlainText(string)

    def stop_worker_scan(self, wait=True):
        for worker in list(self._workers):
            worker.stop()

        if wait:
            for thread in list(self._threads):
                if thread.isRunning() and not thread.wait(15000):
                    self.addLogRow(f'{ctime()} - Поток не завершился за 15 сек.; ожидается завершение текущей операции.')

        self.statusBar.showMessage('Сканирование останавливается...' if any(t.isRunning() for t in self._threads) else 'Сканирование не запущено')
        if not any(t.isRunning() for t in self._threads):
            self._set_stopped_ui()

    def _on_thread_finished(self):
        if not any(thread.isRunning() for thread in self._threads):
            self._set_stopped_ui()

    def _set_stopped_ui(self):
        self.statusBar.showMessage('Сканирование не запущено')
        self.pushButton_start.setDisabled(False)
        self.pushButton_stop.setDisabled(True)

    def shutdown_and_quit(self):
        self.stop_worker_scan(wait=True)
        if any(thread.isRunning() for thread in self._threads):
            self.addLogRow(f'{ctime()} - Выход будет выполнен после штатного завершения операции.')
            for thread in self._threads:
                try:
                    thread.finished.connect(self._quit_if_all_stopped, QtCore.Qt.UniqueConnection)
                except TypeError:
                    pass
        else:
            QtWidgets.QApplication.quit()

    def _quit_if_all_stopped(self):
        if not any(thread.isRunning() for thread in self._threads):
            QtWidgets.QApplication.quit()

    def apply_settings(self, show_success=True):
        input_txt = self.lineEdit_import_path_text.text().strip()
        input_img = self.lineEdit_import_path_img.text().strip()
        output_txt = self.lineEdit_export_text_path.text().strip()
        output_img = self.lineEdit_export_img_path.text().strip()
        restricted_paths = {
            os.path.normcase(os.path.abspath(p)) for p in (output_txt, output_img) if p
        }
        if os.path.normcase(os.path.abspath(input_txt)) in restricted_paths or os.path.normcase(os.path.abspath(input_img)) in restricted_paths:
            self.addLogRow('Пути входов и выходов не могут совпадать, настройки не были сохранены.')
            return False

        cfg = self.agregator.cfg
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
        try:
            self.agregator.write_config_to_file()
            self.agregator.read_create_config()
        except Exception as exc:
            self.addLogRow(f'Ошибка сохранения настроек: {exc}')
            self.agregator.logger.exception('Ошибка сохранения настроек')
            return False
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
    agregator = main_agregator()
    install_exception_hook(agregator)
    app = QtWidgets.QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    MainWindow = QtWidgets.QMainWindow()
    ui = Ui_MainWindow()
    ui.setupUi(MainWindow, agregator)
    app.aboutToQuit.connect(lambda: ui.stop_worker_scan(wait=False))

    if '-start_scan' in sys.argv:
        ui.start_worker_scan()
        ui.tray.showMessage('PDF2WORD', 'Сканирование запущено', QtWidgets.QSystemTrayIcon.Information, 100)
    else:
        ui.mw.show()

    sys.exit(app.exec_())
