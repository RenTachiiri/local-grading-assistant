#!/usr/bin/env python3
"""Local-only grading UI. Python 3.9+, standard library only."""
import argparse
import hashlib
import html
import io
import json
import math
import mimetypes
import os
from pathlib import Path
import posixpath
import re
import secrets
import subprocess
import sys
import tempfile
import threading
import urllib.parse
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read_book(path):
    """Read values and hyperlink metadata only; never open submissions."""
    with zipfile.ZipFile(path) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in ET.fromstring(z.read('xl/sharedStrings.xml')):
                strings.append(''.join(t.text or '' for t in si.iter('{'+NS['s']+'}t')))
        rels = {e.attrib['Id']: e.attrib['Target'] for e in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        sheets = ET.fromstring(z.read('xl/workbook.xml')).find('s:sheets', NS)
        for sheet in sheets:
            target = rels[sheet.attrib['{'+NS['r']+'}id']]
            part = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
            root = ET.fromstring(z.read(part))
            cells = {}
            for c in root.findall('.//s:sheetData/s:row/s:c', NS):
                v = c.find('s:v', NS)
                raw = v.text if v is not None else ''
                if c.attrib.get('t') == 's':
                    value = strings[int(raw)] if raw else ''
                elif c.attrib.get('t') == 'inlineStr':
                    value = ''.join(t.text or '' for t in c.findall('.//s:t', NS))
                else:
                    value = raw or ''
                cells[c.attrib['r']] = value
            header = next((int(re.search(r'\d+', a).group()) for a, v in cells.items() if v == '#title courseoid'), None)
            if header is None:
                continue
            columns = {v: re.sub(r'\d+', '', a) for a, v in cells.items() if re.search(r'\d+$', a).group() == str(header) and v}
            required = {'role', 'userid', 'numid', 'name', 'grade'}
            if not required.issubset(columns):
                raise ValueError('必要な列がありません: '+', '.join(sorted(required-columns.keys())))
            labels = {v.lstrip('# ').strip(): re.sub(r'\d+', '', a) for a, v in cells.items() if re.search(r'\d+$', a).group() == str(header+1) and v}
            if not {'提出', 'フォルダ'}.issubset(labels):
                raise ValueError('提出・フォルダ列が見つかりません。対応形式をREADMEで確認してください。')
            links = {}
            rp = posixpath.dirname(part)+'/_rels/'+posixpath.basename(part)+'.rels'
            targets = {e.attrib['Id']: e.attrib['Target'] for e in ET.fromstring(z.read(rp))} if rp in z.namelist() else {}
            for e in root.findall('s:hyperlinks/s:hyperlink', NS):
                links[e.attrib['ref']] = targets.get(e.attrib.get('{'+NS['r']+'}id'), '')
            records = []
            excluded = 0
            for row in root.findall('s:sheetData/s:row', NS):
                n = int(row.attrib['r'])
                if n <= header+1 or not cells.get(columns['userid']+str(n)):
                    continue
                get = lambda key: cells.get(columns[key]+str(n), '')
                if get('role') != '履修生':
                    excluded += 1
                    continue
                status = cells.get(labels['提出']+str(n), '')
                if status not in ('提出済', '未提出'):
                    raise ValueError('行%dの提出状態が不明です。自動で0点にせず停止しました。' % n)
                grade = get('grade')
                if grade:
                    try:
                        grade = float(grade)
                        if not math.isfinite(grade) or not 0 <= grade <= 10:
                            raise ValueError()
                    except ValueError:
                        raise ValueError('行%dに0〜10点以外の既存得点があります。' % n)
                else:
                    grade = None
                records.append(dict(row=n, student_id=get('numid'), name=get('name'), status=status,
                                    grade=grade, cell=columns['grade']+str(n),
                                    folder=links.get(labels['フォルダ']+str(n), '')))
            if not records:
                raise ValueError('履修生が見つかりません。')
            return part, records, excluded
    raise ValueError('対応する成績表がありません。reportlist.xlsx形式を使ってください。')


def patch_scores(source, output, part, updates):
    """Patch only grade cells; all other ZIP entries remain byte-for-byte intact."""
    with zipfile.ZipFile(source) as zin:
        xml = zin.read(part).decode('utf-8')
        for address, score in updates.items():
            num = format(float(score), '.15g')
            pattern = r'<(?:\w+:)?c\b[^>]*\br=["\']'+re.escape(address)+r'["\'][^>]*?(?:/>|>.*?</(?:\w+:)?c>)'
            found = re.search(pattern, xml, re.S)
            if found:
                old = found.group()
                tag = re.match(r'<((?:\w+:)?c)\b', old).group(1)
                opening = old[:old.index('>')+1].rstrip('>').rstrip('/').rstrip()
                opening = re.sub(r'\s+t=["\'][^"\']*["\']', '', opening)
                prefix = tag[:-1]
                new = opening+'><'+prefix+'v>'+num+'</'+prefix+'v></'+tag+'>'
                xml = xml[:found.start()]+new+xml[found.end():]
            else:
                rownum = re.search(r'\d+', address).group()
                rowpattern = r'(<((?:\w+:)?row)\b[^>]*\br=["\']'+rownum+r'["\'][^>]*>)(.*?)(</\2>)'
                rowmatch = re.search(rowpattern, xml, re.S)
                if not rowmatch:
                    raise ValueError('得点の保存先行が見つかりません。')
                prefix = rowmatch.group(2)[:-3]
                new = '<'+prefix+'c r="'+address+'"><'+prefix+'v>'+num+'</'+prefix+'v></'+prefix+'c>'
                body = rowmatch.group(3)
                def col_number(addr):
                    value = 0
                    for letter in re.sub(r'\d', '', addr): value = value*26+ord(letter)-64
                    return value
                insert = len(body)
                for cell in re.finditer(r'<(?:\w+:)?c\b[^>]*\br=["\']([A-Z]+\d+)["\']', body):
                    if col_number(cell.group(1)) > col_number(address):
                        insert = cell.start(); break
                body = body[:insert]+new+body[insert:]
                xml = xml[:rowmatch.start(3)]+body+xml[rowmatch.end(3):]
        ET.fromstring(xml)
        fd, tempname = tempfile.mkstemp(prefix='.grading-', suffix='.tmp', dir=output.parent)
        try:
            with os.fdopen(fd, 'wb') as file:
                with zipfile.ZipFile(file, 'w') as zout:
                    for item in zin.infolist():
                        zout.writestr(item, xml.encode('utf-8') if item.filename == part else zin.read(item.filename))
                file.flush(); os.fsync(file.fileno())
            os.replace(tempname, output)
        finally:
            if os.path.exists(tempname): os.unlink(tempname)


class GradeBook:
    def __init__(self, source):
        self.source = source.resolve()
        self.base = self.source.parent
        self.output = self.source.with_name(self.source.stem+'_採点済.xlsx')
        self.part, self.records, self.excluded = read_book(self.source)
        self.source_hash = digest(self.source)
        self.lock = threading.RLock()
        self.version = 0
        self.output_hash = None
        if self.output.exists():
            _, saved, _ = read_book(self.output)
            signature = lambda rows: [(r['row'], r['student_id'], r['name'], r['status'], r['folder']) for r in rows]
            if signature(saved) != signature(self.records):
                raise ValueError('既存の採点済Excelと名簿が一致しません。別のフォルダで作業してください。')
            # Verify all source package members except the grade-bearing sheet.
            with zipfile.ZipFile(self.source) as a, zipfile.ZipFile(self.output) as b:
                if set(a.namelist()) != set(b.namelist()) or any(a.read(k) != b.read(k) for k in a.namelist() if k != self.part):
                    raise ValueError('元のExcelが変わっています。採点済ファイルとの整合性を確認してください。')
                def without_grades(content):
                    tree = ET.fromstring(content)
                    addresses = {r['cell'] for r in self.records}
                    for row in tree.findall('s:sheetData/s:row', NS):
                        for cell in list(row):
                            if cell.attrib.get('r') in addresses: row.remove(cell)
                    return ET.tostring(tree)
                if without_grades(a.read(self.part)) != without_grades(b.read(self.part)):
                    raise ValueError('得点以外のセルが変更されています。採点済ファイルとの整合性を確認してください。')
            for record, previous in zip(self.records, saved): record['grade'] = previous['grade']
            self.output_hash = digest(self.output)
        for r in self.records:
            if r['status'] == '未提出': r['grade'] = 0
            r['files'] = []
            r['warning'] = ''
            if r['status'] == '提出済':
                try:
                    raw = urllib.parse.unquote(r['folder'].replace('\\', '/'))
                    if not raw or urllib.parse.urlsplit(raw).scheme or raw.startswith('/'):
                        raise ValueError()
                    folder = (self.base/raw).resolve()
                    folder.relative_to(self.base)
                    if not folder.is_dir(): raise ValueError()
                    r['files'] = sorted((p for p in folder.rglob('*') if p.is_file() and not p.is_symlink() and not any(x.startswith('.') for x in p.relative_to(folder).parts)), key=lambda p: str(p).casefold())
                    for f in r['files']: f.resolve().relative_to(self.base)
                    if not r['files']: r['warning'] = '提出済ですがファイルがありません。自動で0点にはしません。'
                except (ValueError, OSError):
                    r['warning'] = '提出先フォルダが見つかりません。フォルダ構成を確認してください。'
        self.save()

    def save(self):
        if digest(self.source) != self.source_hash:
            raise ValueError('元のExcelが変更されました。保存を停止しました。')
        if self.output_hash is not None and (not self.output.exists() or digest(self.output) != self.output_hash):
            raise ValueError('採点済Excelが別のアプリで変更されました。再起動して確認してください。')
        if self.output_hash is None and self.output.exists():
            raise ValueError('別の採点済ファイルが作成されました。再起動してください。')
        patch_scores(self.source, self.output, self.part, {r['cell']: r['grade'] for r in self.records if r['grade'] is not None})
        self.output_hash = digest(self.output)

    def state(self):
        return dict(records=[{**{k:r[k] for k in ('row','student_id','name','status','grade','warning')},
                              'files':[{'name':f.name,'ext':f.suffix.lower()} for f in r['files']]} for r in self.records],
                    excluded=self.excluded, version=self.version, output=self.output.name)

    def grade(self, row, score, version):
        with self.lock:
            if version != self.version: raise ValueError('別の画面で更新されました。ページを再読み込みしてください。')
            if isinstance(score, bool) or not isinstance(score, (int,float)) or not math.isfinite(score) or not 0 <= score <= 10:
                raise ValueError('点数は0〜10で入力してください。')
            record = next((r for r in self.records if r['row'] == row), None)
            if record is None or record['status'] != '提出済': raise ValueError('採点対象ではありません。')
            before = record['grade']; record['grade'] = score
            try: self.save()
            except Exception:
                record['grade'] = before
                raise
            self.version += 1
            return self.state()

    def file(self, row, index):
        record = next(r for r in self.records if r['row'] == row)
        if index < 0: raise ValueError('Invalid index')
        path = record['files'][index]
        path.resolve().relative_to(self.base)
        return path


def docx_preview(path):
    """Safe simplified DOCX view: paragraphs, tables, embedded images. No remote links."""
    wn = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
          'a':'http://schemas.openxmlformats.org/drawingml/2006/main', 'r':NS['r']}
    import base64
    with zipfile.ZipFile(path) as z:
        relpath = 'word/_rels/document.xml.rels'
        rels = {e.attrib['Id']: e.attrib for e in ET.fromstring(z.read(relpath))} if relpath in z.namelist() else {}
        def render(e):
            tag = e.tag.rsplit('}',1)[-1]
            if tag == 't': return html.escape(e.text or '')
            if tag in ('br','cr'): return '<br>'
            if tag == 'tab': return '&emsp;'
            if tag == 'blip':
                rel = rels.get(e.attrib.get('{'+NS['r']+'}embed'), {})
                member = posixpath.normpath('word/'+rel.get('Target',''))
                mime = mimetypes.guess_type(member)[0] or ''
                if rel.get('TargetMode') != 'External' and member.startswith('word/media/') and mime in ('image/png','image/jpeg','image/gif','image/webp','image/bmp'):
                    return '<img src="data:'+mime+';base64,'+base64.b64encode(z.read(member)).decode()+'">'
                return '<em>［この画像は標準アプリで確認］</em>'
            inner = ''.join(render(child) for child in e)
            wrapper = {'p':'p','tbl':'table','tr':'tr','tc':'td'}.get(tag)
            return '<'+wrapper+'>'+inner+'</'+wrapper+'>' if wrapper else inner
        body = render(ET.fromstring(z.read('word/document.xml')))
    return ('<!doctype html><meta charset="utf-8"><style>body{font:17px/1.8 sans-serif;margin:32px;background:white;color:#18212f}img{max-width:100%;height:auto}table{border-collapse:collapse}td{border:1px solid #bbb;padding:8px}p{white-space:pre-wrap}</style><p style="background:#fff3cf;padding:12px">Word簡易表示：数式・配置・ヘッダーなどは再現されないことがあります。「標準アプリで開く」で原本も確認できます。</p>'+body).encode()


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *_): pass  # Do not put student names or file paths in logs.

    def send(self, code, body, mime='application/json; charset=utf-8', extra=None):
        if isinstance(body, dict): body = json.dumps(body, ensure_ascii=False).encode()
        if isinstance(body, str): body = body.encode()
        self.send_response(code)
        self.send_header('Content-Type', mime)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control','no-store')
        self.send_header('X-Content-Type-Options','nosniff')
        self.send_header('Referrer-Policy','no-referrer')
        self.send_header('Content-Security-Policy', "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-src 'self'; object-src 'self'; connect-src 'self'; frame-ancestors 'self'")
        for k,v in (extra or {}).items(): self.send_header(k,v)
        self.end_headers()
        try: self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError): pass

    def authorized(self):
        host = self.headers.get('Host','')
        return host == '127.0.0.1:'+str(self.server.server_port) and self.path.startswith('/'+self.server.token+'/')

    def do_GET(self):
        if not self.authorized(): return self.send(403, {'error':'アクセスできません。起動時のURLを使用してください。'})
        route = urllib.parse.urlsplit(self.path).path.split('/')[2:]
        try:
            if route == ['']:
                return self.send(200, Path(__file__).with_name('ui.html').read_bytes(), 'text/html; charset=utf-8')
            if route == ['state']:
                with self.server.book.lock: state = self.server.book.state()
                return self.send(200, state)
            if route == ['export']:
                with self.server.book.lock: data = self.server.book.output.read_bytes()
                return self.send(200, data, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', {'Content-Disposition':"attachment; filename*=UTF-8''"+urllib.parse.quote(self.server.book.output.name)})
            if len(route) == 3 and route[0] == 'file':
                file = self.server.book.file(int(route[1]), int(route[2]))
                suffix = file.suffix.lower()
                if suffix == '.docx': return self.send(200, docx_preview(file), 'text/html; charset=utf-8')
                allowed = {'.pdf':'application/pdf','.png':'image/png','.jpg':'image/jpeg','.jpeg':'image/jpeg','.gif':'image/gif','.webp':'image/webp','.bmp':'image/bmp','.avif':'image/avif'}
                if suffix in allowed:
                    return self.send(200, file.read_bytes(), allowed[suffix])
                return self.send(415, {'error':'この形式は「標準アプリで開く」を使用してください。'})
            return self.send(404, {'error':'見つかりません。'})
        except Exception:
            return self.send(400, {'error':'表示できません。「標準アプリで開く」を試してください。'})

    def do_POST(self):
        if not self.authorized() or self.headers.get('X-Grading-Token') != self.server.token:
            return self.send(403, {'error':'アクセスできません。'})
        origin = self.headers.get('Origin')
        if origin and origin != 'http://127.0.0.1:'+str(self.server.server_port):
            return self.send(403, {'error':'アクセスできません。'})
        try:
            length = int(self.headers.get('Content-Length','0'))
            if not 0 < length < 4096: raise ValueError('不正なリクエストです。')
            data = json.loads(self.rfile.read(length))
            route = self.path.split('/')[2:]
            if route == ['grade']:
                return self.send(200, self.server.book.grade(data['row'],data['score'],data['version']))
            if route == ['open']:
                file = self.server.book.file(data['row'],data['index'])
                if file.suffix.lower() not in {'.pdf','.docx','.doc','.odt','.rtf','.txt','.png','.jpg','.jpeg','.gif','.webp','.bmp','.tif','.tiff','.heic','.heif','.avif'}:
                    raise ValueError('この形式の自動起動には対応していません。提出先フォルダから確認してください。')
                if sys.platform == 'darwin': subprocess.Popen(['open',str(file)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                elif os.name == 'nt': os.startfile(str(file))
                else: subprocess.Popen(['xdg-open',str(file)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return self.send(200, {'ok':True})
            return self.send(404, {'error':'見つかりません。'})
        except (ValueError, KeyError, IndexError, StopIteration) as e:
            return self.send(400, {'error':str(e) or '入力を確認してください。'})
        except PermissionError:
            return self.send(409, {'error':'保存できません。採点済ExcelをExcelなどで開いている場合は閉じてください。'})
        except Exception:
            return self.send(500, {'error':'保存に失敗しました。空き容量・書き込み権限を確認してください。点数は確定していません。'})


def discover():
    here = Path(__file__).resolve().parent
    for folder in (here, here.parent, Path.cwd()):
        path = folder/'reportlist.xlsx'
        if path.is_file(): return path
    raise ValueError('reportlist.xlsxが見つかりません。このアプリのフォルダを、reportlist.xlsxと同じ場所に置いてください。')


def main():
    parser = argparse.ArgumentParser(description='ローカル採点アシスタント')
    parser.add_argument('workbook', nargs='?', type=Path)
    parser.add_argument('--no-browser', action='store_true')
    parser.add_argument('--prepare', action='store_true', help='未提出を0点にした採点済Excelを作り終了')
    parser.add_argument('--port', type=int, default=0)
    args = parser.parse_args()
    try:
        source = args.workbook or discover()
        # OS-level lock is released automatically even after a crash.
        lockfile = open(source.with_name('.grading.lock'), 'a+b')
        if os.name == 'nt':
            import msvcrt
            lockfile.seek(0); lockfile.write(b'0'); lockfile.flush(); lockfile.seek(0)
            try: msvcrt.locking(lockfile.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError: raise ValueError('このフォルダの採点UIはすでに起動しています。')
        else:
            import fcntl
            try: fcntl.flock(lockfile, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError: raise ValueError('このフォルダの採点UIはすでに起動しています。')
        book = GradeBook(source)
        if args.prepare:
            print('採点済Excelを準備しました。'); return
        server = ThreadingHTTPServer(('127.0.0.1', args.port), Handler)
        server.book = book
        server.token = secrets.token_urlsafe(24)
        url = 'http://127.0.0.1:%d/%s/' % (server.server_port, server.token)
        print('採点UIを起動しました。終了するときはこのウィンドウで Ctrl+C。', flush=True)
        print(url, flush=True)
        if not args.no_browser: webbrowser.open(url)
        try: server.serve_forever()
        except KeyboardInterrupt: pass
        finally: server.server_close(); lockfile.close()
    except Exception as e:
        print('起動できません: '+str(e), file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__': main()
