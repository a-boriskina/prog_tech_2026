import argparse
import sqlite3
from contextlib import closing
from pathlib import Path

from flask import Flask, render_template, request

def create_app(database=None):
    app = Flask(__name__)
    db_path = Path(database or Path(__file__).with_name('screpysh.sqlite3')).resolve()
    app.jinja_env.filters['filename'] = lambda path: path.replace('\\', '/').rsplit('/', 1)[-1]

    @app.get('/')
    def dashboard():
        ctx = dict(field=request.args.get('field', 'ext'), value=request.args.get('value', ''),
                   missing=request.args.get('missing') == '1', matches=None)
        try:
            with closing(sqlite3.connect(db_path.as_uri() + '?mode=ro', uri=True)) as db:
                db.row_factory = sqlite3.Row
                db.execute('BEGIN')
                fields = [r['name'] for r in db.execute('PRAGMA table_info(letopis)')]
                if not {'size', 'path', 'ext'}.issubset(fields):
                    return render_template('index.html', fatal='Нужна база Летописца с таблицей letopis и полями path, size, ext.'), 503
                ctx.update(fields=fields, total=db.execute('SELECT COUNT(*) FROM letopis').fetchone()[0],
                           top=db.execute('SELECT path,size FROM letopis ORDER BY size DESC, path LIMIT 10').fetchall(),
                           groups=db.execute("SELECT NULLIF(ext,'') AS suffix, COUNT(*) AS n FROM letopis GROUP BY NULLIF(ext,'') ORDER BY n DESC,suffix").fetchall())
                if 'field' in request.args:
                    field = ctx['field']
                    if field not in fields:
                        return render_template('index.html', **ctx, error='Неизвестное поле поиска.'), 400
                    col = '"' + field.replace('"', '""') + '"'
                    clause, params = (f'{col} IS NULL', ()) if ctx['missing'] else (f'{col} COLLATE BINARY = ?', (ctx['value'],))
                    count = db.execute('SELECT COUNT(*) FROM letopis WHERE ' + clause, params).fetchone()[0]
                    pages = max(1, (count + 49) // 50)
                    page = min(pages, max(1, request.args.get('page', 1, type=int)))
                    rows = db.execute(f'SELECT path,ext,size,{col} AS found FROM letopis WHERE {clause} ORDER BY path LIMIT 50 OFFSET ?', (*params, (page-1)*50)).fetchall()
                    ctx.update(matches=count, results=rows, page=page, pages=pages)
        except sqlite3.Error:
            app.logger.exception('Не удалось прочитать базу')
            return render_template('index.html', fatal='Не удалось прочитать SQLite. Проверьте путь к существующей базе, права чтения и доступность файла.'), 503
        return render_template('index.html', **ctx)
    return app

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--db', help='Путь к базе первого задания')
    args = parser.parse_args()
    create_app(args.db).run(host='127.0.0.1', port=5000, debug=False)