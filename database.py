# SQLite 数据库操作

import sqlite3
import os
import sys


def get_db_path():
    """返回数据库文件路径（与 EXE/脚本 同目录）。"""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, 'trpg_data.db')


class Database:
    def __init__(self, db_path=None):
        self.db_path = db_path or get_db_path()
        self.init_db()

    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def init_db(self):
        conn = self._connect()
        conn.executescript('''
            CREATE TABLE IF NOT EXISTS characters (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL DEFAULT '未命名角色',
                created_at TEXT DEFAULT (datetime('now','localtime')),
                updated_at TEXT DEFAULT (datetime('now','localtime'))
            );
            CREATE TABLE IF NOT EXISTS attributes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                character_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                value TEXT NOT NULL DEFAULT '',
                sort_order INTEGER DEFAULT 0,
                FOREIGN KEY (character_id) REFERENCES characters(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                character_id INTEGER NOT NULL,
                filename TEXT NOT NULL,
                file_type TEXT NOT NULL,
                content TEXT NOT NULL,
                created_at TEXT DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (character_id) REFERENCES characters(id) ON DELETE CASCADE
            );
        ''')
        conn.commit()
        conn.close()

    def create_character(self, name='未命名角色'):
        conn = self._connect()
        cur = conn.execute(
            "INSERT INTO characters (name) VALUES (?)", (name,))
        char_id = cur.lastrowid
        conn.commit()
        conn.close()
        return char_id

    def rename_character(self, char_id, name):
        conn = self._connect()
        conn.execute(
            "UPDATE characters SET name=?, updated_at=datetime('now','localtime') WHERE id=?",
            (name, char_id))
        conn.commit()
        conn.close()

    def get_all_characters(self):
        conn = self._connect()
        cur = conn.execute(
            "SELECT id, name, created_at, updated_at FROM characters ORDER BY id")
        rows = cur.fetchall()
        conn.close()
        return [{'id': r[0], 'name': r[1], 'created_at': r[2], 'updated_at': r[3]} for r in rows]

    def delete_character(self, char_id):
        conn = self._connect()
        conn.execute("DELETE FROM characters WHERE id=?", (char_id,))
        conn.commit()
        conn.close()

    def save_attributes(self, char_id, attrs):
        """attrs: list of {name, value, sort_order}。
           先清除该角色旧属性，再批量写入。"""
        conn = self._connect()
        conn.execute("DELETE FROM attributes WHERE character_id=?", (char_id,))
        for i, attr in enumerate(attrs):
            conn.execute(
                "INSERT INTO attributes (character_id, name, value, sort_order) VALUES (?,?,?,?)",
                (char_id, attr['name'], str(attr['value']), attr.get('sort_order', i)))
        conn.execute(
            "UPDATE characters SET updated_at=datetime('now','localtime') WHERE id=?",
            (char_id,))
        conn.commit()
        conn.close()

    def get_attributes(self, char_id):
        conn = self._connect()
        cur = conn.execute(
            "SELECT name, value, sort_order FROM attributes WHERE character_id=? ORDER BY sort_order",
            (char_id,))
        rows = cur.fetchall()
        conn.close()
        return [{'name': r[0], 'value': r[1], 'sort_order': r[2]} for r in rows]

    def get_attributes_dict(self, char_id):
        """返回 {name: value} 字典。"""
        attrs = self.get_attributes(char_id)
        return {a['name']: a['value'] for a in attrs}

    def delete_database(self):
        """删除数据库文件。"""
        try:
            if os.path.exists(self.db_path):
                os.remove(self.db_path)
        except OSError:
            pass

    # 日志管理
    def add_log(self, char_id, filename, file_type, content):
        conn = self._connect()
        cur = conn.execute(
            "INSERT INTO logs (character_id, filename, file_type, content) VALUES (?,?,?,?)",
            (char_id, filename, file_type, content))
        log_id = cur.lastrowid
        conn.commit()
        conn.close()
        return log_id

    def get_logs(self, char_id):
        conn = self._connect()
        cur = conn.execute(
            "SELECT id, filename, file_type, created_at FROM logs WHERE character_id=? ORDER BY id",
            (char_id,))
        rows = cur.fetchall()
        conn.close()
        return [{'id': r[0], 'filename': r[1], 'file_type': r[2], 'created_at': r[3]} for r in rows]

    def get_log(self, log_id):
        conn = self._connect()
        cur = conn.execute(
            "SELECT id, filename, file_type, content, created_at FROM logs WHERE id=?", (log_id,))
        row = cur.fetchone()
        conn.close()
        if row:
            return {'id': row[0], 'filename': row[1], 'file_type': row[2],
                    'content': row[3], 'created_at': row[4]}
        return None

    def delete_log(self, log_id):
        conn = self._connect()
        conn.execute("DELETE FROM logs WHERE id=?", (log_id,))
        conn.commit()
        conn.close()
