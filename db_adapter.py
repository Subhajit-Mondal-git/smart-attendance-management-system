
import os
import sqlite3
import ssl

from urllib.parse import urlparse, unquote
import pg8000.dbapi

class HybridRow(dict):

    def __init__(self, columns, values):
        super().__init__(zip(columns, values))
        self._values = tuple(values)

    def __getitem__(self, key):
        if isinstance(key, (int, slice)):
            return self._values[key]

        return super().__getitem__(key)

class PostgreSQLCursor:

    def __init__(self, cursor):
        self.cursor = cursor

    def _convert_row(self, row):
        if row is None:
            return None

        columns = [
            column[0]
            for column in self.cursor.description
        ]

        return HybridRow(columns, row)

    def fetchone(self):
        return self._convert_row(self.cursor.fetchone())

    def fetchall(self):
        return [
            self._convert_row(row)
            for row in self.cursor.fetchall()
        ]

    @property
    def rowcount(self):
        return self.cursor.rowcount

    @property
    def description(self):
        return self.cursor.description


class PostgreSQLConnection:

    def __init__(self, connection):
        self.connection = connection

    def execute(self, query, parameters=()):
        query = query.replace("?", "%s")

        cursor = self.connection.cursor()
        cursor.execute(query, parameters)

        return PostgreSQLCursor(cursor)

    def executemany(self, query, parameters):
        query = query.replace("?", "%s")

        cursor = self.connection.cursor()
        cursor.executemany(query, parameters)

        return PostgreSQLCursor(cursor)

    def commit(self):
        self.connection.commit()

    def rollback(self):
        self.connection.rollback()

    def close(self):
        self.connection.close()


def get_database_connection(database_url, sqlite_path):

    # Local development: SQLite
    if not database_url:

        connection = sqlite3.connect(sqlite_path)
        connection.row_factory = sqlite3.Row

        connection.execute("PRAGMA foreign_keys = ON")

        return connection

    # Online deployment: PostgreSQL
    parsed = urlparse(database_url)

    if parsed.scheme not in ("postgres", "postgresql"):
        raise ValueError("Invalid PostgreSQL DATABASE_URL")

    ssl_context = None

    if parsed.hostname not in ("localhost", "127.0.0.1"):
        ssl_context = ssl.create_default_context()
        ssl_context.check_hostname = False
        ssl_context.verify_mode = ssl.CERT_NONE

    connection = pg8000.dbapi.connect(
        user=unquote(parsed.username or ""),
        password=unquote(parsed.password or ""),
        host=parsed.hostname,
        port=parsed.port or 5432,
        database=parsed.path.lstrip("/"),
        ssl_context=ssl_context
    )

    return PostgreSQLConnection(connection)

DATABASE_INTEGRITY_ERRORS = (
    sqlite3.IntegrityError,
    pg8000.dbapi.IntegrityError
)

DATABASE_ERRORS = (
    sqlite3.Error,
    pg8000.dbapi.Error
)

def is_integrity_error(error):
    return isinstance(error, DATABASE_INTEGRITY_ERRORS)