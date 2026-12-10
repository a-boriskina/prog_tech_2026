import os
import sqlite3
from contextlib import closing
from pathlib import Path
import pandas as pd
import info

# служебная функция "словарь обработчиков файлов": собирает из модуля info все функции на get_
_HANDLERS = {k[4:]: v for k, v in vars(info).items() if k.startswith('get_')
             and k not in ('get_default', 'get_unknown')}

# список всех столбцов, которые будут в БД
_COLUMNS = tuple(dict.fromkeys(info.get_default.attr + [col for fn in _HANDLERS.values()
                                                       for col in fn.attr] + ['error']))

# набор имен столбцов, которые должны быть целыми числами в базе
_INT = set('size width height frames loop bitrate paragraphs tables sections sheet_count '
           'slides slide_width_emu slide_height_emu chars words lines rtf_version pages '
           'encrypted links images'.split())

# набор имен столбцов, которые должны быть числами с плавающей точкой
_REAL = {'duration_s', 'fps'}

# сам Летописец
class Letopisec:
    def __init__(self, database='screpysh.sqlite3'):
        # абсолютный путь БД нужен в том числе для исключения самой БД из обхода
        self.database = Path(database).resolve()

    def collect(self, path):
        # собирает одну строку
        row = {'path': str(path), 'ext': Path(path).suffix[1:].lower()}
        try:
            row.update(info.get_default(path))
            # если расширение неизвестно, сохранятся только общие поля
            handler = _HANDLERS.get(row['ext'], info.get_unknown)
            row.update(handler(path))
        except Exception as exc:
            # если что-то пошло не так, в поле error запишется ошибка
            row['error'] = f'{type(exc).__name__}: {exc}'
        return row

    def rebuild(self, paths):
        # пересобирает таблицу
        excluded = {os.path.normcase(str(self.database) + suffix)
                    for suffix in ('', '-wal', '-shm', '-journal')} # база и ее файлы не считаются при обходе
        types = {k: 'INTEGER' if k in _INT else 'REAL' if k in _REAL else 'TEXT'
                 for k in _COLUMNS}
        types['path'] = 'TEXT PRIMARY KEY NOT NULL' # путь как первичный ключ
        schema = ', '.join(f'"{k}" {v}' for k, v in types.items())
        columns = ', '.join(f'"{k}"' for k in _COLUMNS)
    
        insert = f"INSERT INTO letopis ({columns}) VALUES ({', '.join('?' for _ in _COLUMNS)})" # шаблон запроса на вставку
        count = 0

        with closing(sqlite3.connect(self.database)) as db, db:
            db.execute('BEGIN IMMEDIATE')
            db.execute('DROP TABLE IF EXISTS letopis')
            db.execute(f'CREATE TABLE letopis ({schema})')
            for path in paths:
                if os.path.normcase(os.path.realpath(path)) in excluded:
                    continue
                row = self.collect(path)
                values = (row.get(k) for k in _COLUMNS)
                db.execute(insert, tuple(
                    None if isinstance(v, str) and not v.strip() else v
                    for v in values
                ))
                count += 1
            if db.execute('SELECT COUNT(*) FROM letopis').fetchone()[0] != count:
                raise RuntimeError('Не совпало число записей')
        return count

    def preview(self, limit=20):
        with closing(sqlite3.connect(self.database)) as db:
            return pd.read_sql_query('SELECT * FROM letopis ORDER BY path LIMIT ?', db,
                                     params=(limit,)).dropna(axis='columns', how='all')
