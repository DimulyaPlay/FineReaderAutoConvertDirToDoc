import os
import sqlite3
import stat
from dataclasses import dataclass

NON_INPUT_ATTRIBUTES = (
    stat.FILE_ATTRIBUTE_HIDDEN | stat.FILE_ATTRIBUTE_SYSTEM | stat.FILE_ATTRIBUTE_TEMPORARY
)


def canonical_path(path):
    return os.path.normcase(os.path.realpath(os.path.abspath(path)))


def file_version(info):
    if not stat.S_ISREG(info.st_mode) or getattr(info, 'st_file_attributes', 0) & NON_INPUT_ATTRIBUTES:
        return None
    return ':'.join(str(value) for value in (
        info.st_size, info.st_mtime_ns, info.st_ctime_ns, info.st_ino,
    ))


def proof_identity(info):
    version = file_version(info)
    if (version is None or not info.st_ino or info.st_nlink != 1
            or getattr(info, 'st_file_attributes', 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT):
        return None
    return f'{info.st_dev}:{version}'


@dataclass
class ConversionReceipt:
    source: str = ''
    output: str = ''
    output_path: str = ''


class JobState:
    def __init__(self, path):
        self.connection = sqlite3.connect(path, timeout=5)
        try:
            with self.connection:
                self.connection.execute("""
                    CREATE TABLE IF NOT EXISTS jobs (
                        source TEXT NOT NULL,
                        target TEXT NOT NULL,
                        mode TEXT NOT NULL,
                        version TEXT NOT NULL,
                        status TEXT NOT NULL,
                        attempts INTEGER NOT NULL,
                        retry_at REAL NOT NULL,
                        error TEXT NOT NULL,
                        PRIMARY KEY (source, target, mode)
                    )
                """)
                self.connection.execute("""
                    CREATE TABLE IF NOT EXISTS processed_pdfs (
                        source TEXT NOT NULL, target TEXT NOT NULL, mode TEXT NOT NULL,
                        version TEXT NOT NULL, proof TEXT NOT NULL, completed_at REAL NOT NULL,
                        PRIMARY KEY (source, target, mode)
                    )
                """)
                self.connection.execute("""
                    CREATE TABLE IF NOT EXISTS created_word (
                        path TEXT PRIMARY KEY, proof TEXT NOT NULL, completed_at REAL NOT NULL
                    )
                """)
                self.connection.execute("""
                    CREATE TABLE IF NOT EXISTS retention_notices (
                        path TEXT PRIMARY KEY, proof TEXT NOT NULL
                    )
                """)
                self.connection.execute("""
                    CREATE INDEX IF NOT EXISTS pdf_receipt_age ON processed_pdfs (completed_at)
                """)
                self.connection.execute("""
                    CREATE INDEX IF NOT EXISTS word_receipt_age ON created_word (completed_at)
                """)
        except sqlite3.Error:
            self.connection.close()
            raise

    def close(self):
        self.connection.close()

    def reset_failures(self):
        with self.connection:
            self.connection.execute("DELETE FROM jobs WHERE status = 'failed'")

    def get(self, key, version):
        return self.connection.execute("""
            SELECT status, attempts, retry_at FROM jobs
            WHERE source = ? AND target = ? AND mode = ? AND version = ?
        """, (*key, version)).fetchone()

    def save(self, key, version, status, attempts, retry_at=0, error=''):
        with self.connection:
            self._write_job(key, version, status, attempts, retry_at, error)

    def _write_job(self, key, version, status, attempts, retry_at=0, error=''):
        self.connection.execute("""
            INSERT OR REPLACE INTO jobs
            (source, target, mode, version, status, attempts, retry_at, error)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (*key, version, status, attempts, retry_at, error))

    def complete(self, key, version, attempts, receipt, now):
        with self.connection:
            self._write_job(key, version, 'done', attempts)
            if receipt.source and receipt.output:
                self.connection.execute("""
                    INSERT OR REPLACE INTO processed_pdfs VALUES (?, ?, ?, ?, ?, ?)
                """, (*key, version, receipt.source, now))
            if receipt.output:
                self.connection.execute("""
                    INSERT OR REPLACE INTO created_word VALUES (?, ?, ?)
                """, (receipt.output_path or key[1], receipt.output, now))

    def expired_pdf_jobs(self, cutoff):
        return self.connection.execute("""
            WITH candidates AS (
                SELECT DISTINCT source, version FROM processed_pdfs WHERE completed_at <= ?
            )
            SELECT j.source, j.version, j.target, j.mode, j.status, p.proof, p.completed_at
            FROM candidates c JOIN jobs j ON j.source = c.source AND j.version = c.version
            LEFT JOIN processed_pdfs p ON p.source = j.source AND p.target = j.target
                AND p.mode = j.mode AND p.version = j.version
            ORDER BY j.source, j.version
        """, (cutoff,)).fetchall()

    def forget_pdf(self, source, version):
        with self.connection:
            self.connection.execute("DELETE FROM processed_pdfs WHERE source = ? AND version = ?",
                                    (source, version))

    def expired_word(self, cutoff):
        return self.connection.execute("""
            SELECT path, proof FROM created_word WHERE completed_at <= ?
        """, (cutoff,)).fetchall()

    def forget_word(self, path, proof):
        with self.connection:
            self.connection.execute("DELETE FROM created_word WHERE path = ? AND proof = ?", (path, proof))

    def notices(self):
        return dict(self.connection.execute("SELECT path, proof FROM retention_notices"))

    def save_notice(self, path, proof):
        with self.connection:
            self.connection.execute("INSERT OR REPLACE INTO retention_notices VALUES (?, ?)", (path, proof))

    def forget_notice(self, path, proof):
        with self.connection:
            self.connection.execute("DELETE FROM retention_notices WHERE path = ? AND proof = ?", (path, proof))
