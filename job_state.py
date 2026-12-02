import os
import sqlite3
import stat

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
            self.connection.execute("""
                INSERT OR REPLACE INTO jobs
                (source, target, mode, version, status, attempts, retry_at, error)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (*key, version, status, attempts, retry_at, error))
