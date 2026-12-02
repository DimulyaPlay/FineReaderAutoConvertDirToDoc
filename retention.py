import ctypes
import hashlib
import os
import tempfile
import time
from itertools import groupby
from pathlib import Path

from job_state import canonical_path, proof_identity

SECONDS_PER_DAY = 86400
CLEANUP_INTERVAL = 60


def remove_verified(path, proof, stop_event):
    """Verify and delete the same Windows file handle, with no sharing."""
    if os.name != 'nt':
        return False
    expected_identity, _, expected_hash = proof.rpartition(':')
    if not expected_identity or len(expected_hash) != 64:
        return False
    import msvcrt
    from ctypes import wintypes

    GENERIC_READ, DELETE = 0x80000000, 0x00010000
    OPEN_EXISTING, OPEN_REPARSE_POINT, FILE_DISPOSITION_INFO = 3, 0x00200000, 4
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    open_file = kernel.CreateFileW
    open_file.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                          wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    open_file.restype = wintypes.HANDLE
    close_handle = kernel.CloseHandle
    close_handle.argtypes = [wintypes.HANDLE]
    close_handle.restype = wintypes.BOOL
    mark_for_deletion = kernel.SetFileInformationByHandle
    mark_for_deletion.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD]
    mark_for_deletion.restype = wintypes.BOOL

    name = os.path.abspath(path)
    if not name.startswith('\\\\?\\'):
        name = '\\\\?\\UNC\\' + name[2:] if name.startswith('\\\\') else '\\\\?\\' + name
    handle = open_file(name, GENERIC_READ | DELETE, 0, None, OPEN_EXISTING, OPEN_REPARSE_POINT, None)
    if handle == ctypes.c_void_p(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        descriptor = msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
    except Exception:
        close_handle(handle)
        raise

    with os.fdopen(descriptor, 'rb') as stream:
        if stop_event.is_set() or proof_identity(os.fstat(descriptor)) != expected_identity:
            return False
        digest = hashlib.sha256()
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            if stop_event.is_set():
                return False
            digest.update(chunk)
        if digest.hexdigest() != expected_hash or stop_event.is_set():
            return False
        delete = ctypes.c_ubyte(1)
        if not mark_for_deletion(handle, FILE_DISPOSITION_INFO, ctypes.byref(delete), ctypes.sizeof(delete)):
            raise ctypes.WinError(ctypes.get_last_error())
    return True


class Retention:
    def __init__(self, cfg, modes, stop_event, log):
        self.cfg = cfg
        self.stop_event = stop_event
        self.log = log
        self.modes = [(mode, canonical_path(source), canonical_path(target), prefix, supports)
                      for mode, source, target, prefix, supports in modes]
        inputs = [source for _, source, _, _, _ in self.modes] if modes else (
            cfg.input_path_txt, cfg.input_path_img,
        )
        outputs = [target for _, _, target, _, _ in self.modes] if modes else (
            cfg.output_path_text, cfg.output_path_img,
        )
        self.inputs = {canonical_path(path) for path in inputs if path}
        self.outputs = {canonical_path(path) for path in outputs if path}
        self.reported_errors = set()

    def _warn(self, path, error):
        if path not in self.reported_errors:
            self.cfg.logger.warning('Очистка: %s: %s', path, error)
            self.log(f'Очистка: {path}: {error}')
            self.reported_errors.add(path)

    def _remove(self, path, proof):
        try:
            deleted = remove_verified(path, proof, self.stop_event)
        except FileNotFoundError:
            self.reported_errors.discard(path)
            return True
        except OSError as exc:
            self._warn(path, exc)
            return False
        self.reported_errors.discard(path)
        if deleted:
            self.cfg.logger.info('Автоочистка удалила %s', path)
            self.log(f'Автоочистка удалила {path}')
        return deleted

    def sync_notices(self, state):
        expected = {}
        policies = (
            (self.cfg.cleanup_pdf, self.cfg.cleanup_pdf_days, self.inputs, 'Обработанные PDF',
             'Срок отсчитывается от завершения всех применимых режимов обработки PDF.'),
            (self.cfg.cleanup_word, self.cfg.cleanup_word_days, self.outputs, 'Созданные файлы Word',
             'Срок отсчитывается от создания документа этой программой.'),
        )
        for enabled, days, folders, label, details in policies:
            if enabled:
                title = f'{label} хранятся {days} дн., после чего удаляются автоматически'
                for folder in folders:
                    path = os.path.join(folder, title + '.txt')
                    data = f'{title}.\n\n{details}\nЗаменённые и изменённые файлы сохраняются.\n'
                    expected[os.path.normcase(path)] = (path, data.encode('utf-8-sig'))

        for key, (path, data) in expected.items():
            if self.stop_event.is_set():
                return
            if os.path.lexists(path):
                continue
            try:
                with tempfile.TemporaryDirectory(prefix='.pdf2word-notice-', dir=os.path.dirname(path)) as staging:
                    ready = Path(staging) / 'notice.txt'
                    ready.write_bytes(data)
                    identity = proof_identity(ready.stat())
                    # Windows rename leaves an existing destination intact.
                    if os.name == 'nt' and identity:
                        os.rename(ready, path)
                        state.save_notice(key, f'{identity}:{hashlib.sha256(data).hexdigest()}')
                self.reported_errors.discard(path)
            except FileExistsError:
                continue
            except OSError as exc:
                self._warn(path, exc)

        for path, proof in state.notices().items():
            if self.stop_event.is_set():
                return
            if path not in expected and self._remove(path, proof):
                state.forget_notice(path, proof)

    def _clean_pdfs(self, state, cutoff):
        for (path, version), records in groupby(state.expired_pdf_jobs(cutoff), key=lambda row: row[:2]):
            if self.stop_event.is_set():
                return
            folder, name = os.path.split(path)
            if folder not in self.inputs or not name.lower().endswith('.pdf'):
                continue
            records = list(records)
            required = {
                (os.path.normcase(os.path.join(target, self.cfg.output_name(name, mode))), mode)
                for mode, source, target, prefix, supports in self.modes
                if folder == source and name.lower().startswith(prefix.lower()) and supports(name)
            }
            if not required.issubset({(row[2], row[3]) for row in records}):
                continue
            proofs = {row[5] for row in records}
            if len(proofs) != 1 or any(row[4] != 'done' or not row[5] or row[6] > cutoff for row in records):
                continue
            if self._remove(path, next(iter(proofs))):
                state.forget_pdf(path, version)

    def run_once(self, state, now=None):
        self.sync_notices(state)
        now = time.time() if now is None else now
        if self.cfg.cleanup_pdf:
            self._clean_pdfs(state, now - self.cfg.cleanup_pdf_days * SECONDS_PER_DAY)
        if self.cfg.cleanup_word:
            for path, proof in state.expired_word(now - self.cfg.cleanup_word_days * SECONDS_PER_DAY):
                if self.stop_event.is_set():
                    return
                if (os.path.dirname(path) in self.outputs and Path(path).suffix.lower() in ('.doc', '.docx')
                        and self._remove(path, proof)):
                    state.forget_word(path, proof)
