import hashlib
import json
import os
import re
from datetime import datetime
from pathlib import Path
from zipfile import ZipFile

import av
from bs4 import BeautifulSoup
from defusedxml import ElementTree as ET
from charset_normalizer import from_bytes
from docx import Document
from openpyxl import load_workbook
from PIL import Image, ExifTags
from pptx import Presentation
from pypdf import PdfReader
from striprtf.striprtf import rtf_to_text
from pypdf.generic import IndirectObject

def fields(names):
    # декоратор, пример: @fields('width height') добавляет функции .attr = ['width', 'height']
    def decorate(fn):
        fn.attr = names.split()
        return fn
    return decorate

def _safe(v):
    # готовит вложенные метаданные к JSON, не копируя бинарные профили в таблицу
    if isinstance(v, bytes):
        return {'bytes': len(v), 'sha256': hashlib.sha256(v).hexdigest()}
    if isinstance(v, dict):
        return {str(k): _safe(x) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [_safe(x) for x in v]
    return v

def _json(v): # пустые структуры в БД будут NULL
    if v is None or (isinstance(v, (dict, list, tuple)) and not v):
        return None 
    return json.dumps(_safe(v), ensure_ascii=True, default=str, sort_keys=True)

# обработчик по умолчанию (для файлов всех типов): размер в байтах, путь, расширение, время изменения содержимого, время изменения атрибутов
@fields('size path ext mtime ctime')
def get_default(path):
    s = os.stat(path)
    def stamp(t):
        return datetime.fromtimestamp(t).strftime('%Y-%m-%d %H:%M:%S')
    return dict(size=s.st_size, path=str(path), ext=Path(path).suffix[1:].lower(),
                mtime=stamp(s.st_mtime), ctime=stamp(s.st_ctime))

# для файлов с неизвестным расширением: пустой словарь
@fields('')
def get_unknown(path):
    return {}

# обработчик изображений: ширина, высота, формат, цветовой режим, число кадров (для анимаций), доп. информация, exif и число повторов для анимации 
@fields('width height format color_mode frames image_info exif loop')
def get_jpg(path):
    with Image.open(path) as im:
        ex = im.getexif()
        tags = {ExifTags.TAGS.get(k, str(k)): v for k, v in ex.items()}
        for key, name, mapping in [(34665, 'ExifIFD', ExifTags.TAGS),
                                   (34853, 'GPS', ExifTags.GPSTAGS)]:
            if key in ex:
                tags[name] = {mapping.get(k, str(k)): v for k, v in ex.get_ifd(key).items()}
        extra = dict(im.info)
        extra.update(getattr(im, 'text', {}))
        return dict(width=im.width, height=im.height, format=im.format,
                    color_mode=im.mode, frames=getattr(im, 'n_frames', 1),
                    image_info=_json(extra), exif=_json(tags) if tags else None,
                    loop=extra.get('loop'))

# та же функция и для других типов изображений
get_jpeg = get_png = get_gif = get_webp = get_bmp = get_jpg # bmp – из Русского космоса (просто добавить)

# обработчик видео: формат, длительность (сек), общий битрейт, разрешение, частота кадров в секунду, дорожки, метаданные
@fields('format duration_s bitrate width height codec fps streams media_tags')
def get_mp4(path):
    with av.open(str(path), options={'protocol_whitelist': 'file'}) as c:
        # duration контейнера измеряется в единицах FFmpeg, а в таблице — в секундах
        result = dict(format=c.format.name, duration_s=c.duration / av.time_base
                      if c.duration is not None else None, bitrate=c.bit_rate or None,
                      media_tags=_json(dict(c.metadata)))
        streams = []
        for s in c.streams:
            ctx = s.codec_context
            # данные о дорожке
            d = dict(index=s.index, type=s.type, time_base=str(s.time_base),
                     frames=s.frames or None, duration_ticks=s.duration,
                     tags=dict(s.metadata), codec=getattr(ctx, 'name', None))
            if s.type == 'video':
                d.update(width=s.width, height=s.height, fps=float(s.average_rate)
                         if s.average_rate else None, pixel_format=s.pix_fmt)
                # в простые SQL-поля выносим первую видеодорожку, полный список с аудио и субтитрами попадает в streams
                if 'width' not in result:
                    result.update({k: d[k] for k in ('width','height','codec','fps')})
            elif s.type == 'audio':
                d.update(sample_rate=s.sample_rate, channels=s.channels)
            streams.append(d)
        return dict(result, streams=_json(streams))

get_mkv = get_mov = get_avi = get_webm = get_mpg = get_mp4 # и mpg – Русский Космос (тоже просто добавить)

# теперь документы MS Office
def _office(path):
    # офисовские файлы как zip-архивы с xml внутри
    groups = {}
    with ZipFile(path) as z:
        # core — авторство и даты, app — свойства приложения, custom — поля пользователя
        for group in ('core', 'app', 'custom'):
            name = f'docProps/{group}.xml'
            if name in z.namelist():
                root = ET.fromstring(z.read(name))
                groups[group] = {e.get('name', e.tag.split('}')[-1]): ''.join(e.itertext())
                                 for e in root}
    core = groups.get('core', {})
    return dict(title=core.get('title'), author=core.get('creator'),
                subject=core.get('subject'), keywords=core.get('keywords'),
                created=core.get('created'), modified=core.get('modified'),
                office_props=_json(groups))

# для всех офисовских файлов: заголовок, автор, тема, ключевые слова, дата создания, дата изменения, свойства из docProps/
_OFFICE = 'title author subject keywords created modified office_props '

# обработчик doc: + число абзацев, число таблиц, число разделов разметки
@fields(_OFFICE + 'paragraphs tables sections')
def get_docx(path):
    doc = Document(path)
    return dict(_office(path), paragraphs=len(doc.paragraphs), tables=len(doc.tables),
                sections=len(doc.sections))

# + число листов, листы (обработчик xlsx)
@fields(_OFFICE + 'sheet_count sheets')
def get_xlsx(path):
    wb = load_workbook(path, read_only=True, keep_links=False)
    try:
        sheets = [dict(name=n, state=wb[n].sheet_state,
                       rows=getattr(wb[n], 'max_row', None),
                       columns=getattr(wb[n], 'max_column', None)) for n in wb.sheetnames]
        return dict(_office(path), sheet_count=len(sheets), sheets=_json(sheets))
    finally:
        wb.close()

# + число слайдов, размеры слайда в EMU (внутренняя единица в Office) – обработчик PowerPoint
@fields(_OFFICE + 'slides slide_width_emu slide_height_emu')
def get_pptx(path):
    p = Presentation(path)
    return dict(_office(path), slides=len(p.slides), slide_width_emu=p.slide_width,
                slide_height_emu=p.slide_height)

# подсчет статистики
def _stats(text):
    return dict(chars=len(text), words=len(text.split()), lines=len(text.splitlines()))

# обработчик txt: кодировка + статистики
@fields('encoding chars words lines')
def get_txt(path):
    raw = Path(path).read_bytes()
    try:
        enc = 'utf-8-sig' if raw.startswith(b'\xef\xbb\xbf') else 'utf-8'
        if b'\x00' in raw:
            raise ValueError('possible wide encoding')
        text = raw.decode(enc)
    except ValueError:
        # при ошибке декодирования или нулевом байте библиотека предлагает наиболее вероятную кодировку
        match = from_bytes(raw).best()
        if match is None:
            raise ValueError('Не удалось определить кодировку')
        enc, text = match.encoding, str(match)
    return dict(_stats(text), encoding=enc)

# обработчик rtf: кодировка, статистики, название, автор, тема, ключевые слова и версия rtf
@fields('encoding chars words lines title author subject keywords rtf_version')
def get_rtf(path):
    raw = Path(path).read_bytes()
    header = re.match(rb'\s*\{\\rtf(\d+)', raw)
    if not header:
        raise ValueError('Отсутствует заголовок RTF')
    cp = re.search(rb'\\ansicpg(\d+)', raw[:4096])
    enc = 'cp' + cp[1].decode() if cp else 'cp1252'
    src = raw.decode(enc)
    result = dict(_stats(rtf_to_text(src, encoding=enc)), encoding=enc,
                  rtf_version=int(header[1]))
    for key in ('title', 'author', 'subject', 'keywords'):
        m = re.search(r'\{\\' + key + r'\s+((?:\\[{}]|[^{}])*)\}', src)
        if m:
            result[key] = rtf_to_text('{' + m[1] + '}', encoding=enc)
    return result

def _resolve_pdf_meta(value): # разрешает ссылки на объекты внутри pdf
    if isinstance(value, IndirectObject):
        return value.get_object()
    return value

# обработчик pdf: число страниц, название, автор, тема, ключевые слова, дата создания, дата изменения, программа создания, флаг шифрования, метаданные, список размеров страниц
@fields('pages title author subject keywords created modified producer encrypted pdf_info page_sizes_pt')
def get_pdf(path):
    with open(path, 'rb') as f:
        pdf = PdfReader(f)
        if pdf.is_encrypted and not pdf.decrypt(''):
            return {'encrypted': 1}
        m = {k: _resolve_pdf_meta(v) for k, v in (pdf.metadata or {}).items()}
        sizes = [[float(p.mediabox.width), float(p.mediabox.height)] for p in pdf.pages]
        return dict(pages=len(sizes), encrypted=int(pdf.is_encrypted), pdf_info=_json(m),
                    page_sizes_pt=_json(sizes), title=m.get('/Title'), author=m.get('/Author'),
                    subject=m.get('/Subject'), keywords=m.get('/Keywords'),
                    created=m.get('/CreationDate'), modified=m.get('/ModDate'),
                    producer=m.get('/Producer'))

# обработчик html: кодировка, название, автор, описание, ключевые слова, язык, метаданные из соотв. тегов, количество ссылок, количество изображений
@fields('encoding title author description keywords language html_meta links images')
def get_html(path):
    soup = BeautifulSoup(Path(path).read_bytes(), 'html.parser')
    meta = [dict(t.attrs) for t in soup.find_all('meta')]
    named = {m['name'].lower(): m.get('content') for m in meta if m.get('name')}
    return dict(encoding=soup.original_encoding, title=soup.title.get_text(strip=True)
                if soup.title else None, author=named.get('author'),
                description=named.get('description'), keywords=named.get('keywords'),
                language=soup.html.get('lang') if soup.html else None, html_meta=_json(meta),
                links=len(soup.find_all('a', href=True)), images=len(soup.find_all('img')))

get_htm = get_html # потому что Русский космос, там htm