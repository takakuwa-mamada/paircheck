"""PairCheck — read only the chosen fields and reconcile in whole yen."""
import csv
import io
import re
import unicodedata
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl

MAX_BYTES = 2 * 1024**2
MAX_ROWS = 5000
MAX_COLS = 60
MAX_TOTAL = 999_999_999_999_999
HELP = {
    '不足': '振込手数料の負担区分と、後日の追加入金を確認してください。',
    '超過': '二重振込や、別の請求分を含む合算入金の可能性を確認してください。',
    '入金未確認': '対象期間と入金明細の番号を確認してください。未払いとは断定できません。',
    '請求なし': '請求一覧の対象期間や、番号の転記ミスを確認してください。',
    '請求重複': '同じ番号の請求が複数あります。明細行か重複登録かを確認してください。',
    '番号不明': '元データに請求番号を補ってください。空欄同士は照合していません。',
    '金額不明': '空欄、負数、小数、不正な区切り等があります。金額を直して再照合してください。',
    '一致': '請求額と、この番号に対応する入金額の合計が一致しています。'
}


def normalize(value):
    return unicodedata.normalize("NFKC", str(value)).strip()


def amount(value):
    """Do not coerce missing/invalid amounts to zero or round fractions."""
    value = normalize(value)
    if not re.fullmatch(r'¥? *(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+) *円?', value):
        return None
    digits = re.sub('[^0-9]', '', value)
    return int(digits) if len(digits) <= 12 else None


def as_string(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def cells_from_file(name, data):
    if not data or len(data) > MAX_BYTES:
        raise ValueError('空ファイル、または2MBを超えるファイルです。')
    ext = Path(name).suffix.lower()
    if ext == '.csv':
        try:
            content = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            try:
                content = data.decode('cp932')
            except UnicodeDecodeError:
                raise ValueError('CSVはUTF-8またはCP932で保存してください。') from None
        if '\x00' in content:
            raise ValueError('文字コードまたはCSV形式を確認してください。')
        yield from csv.reader(io.StringIO(content, newline=''), strict=True)
    elif ext == '.xlsx':
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            parts = archive.infolist()
            if len(parts) > 400 or sum(p.file_size for p in parts) > 16 * 1024**2:
                raise ValueError('Excelの展開サイズが上限を超えました。必要な列だけをCSVで保存してください。')
        book = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False, keep_links=False)
        try:
            sheet = book.worksheets[0]
            if (sheet.max_column or 0) > MAX_COLS or (sheet.max_row or 0) > MAX_ROWS + 1:
                raise ValueError('Excelの使用範囲が大きすぎます。不要な行と列の書式も削除してください。')
            sheet.reset_dimensions()
            for row in sheet.iter_rows():
                if any(c.data_type in ('f', 'e') for c in row):
                    raise ValueError('数式またはエラーセルがあります。値のみを貼り付けた表を使用してください。')
                yield [as_string(c.value) for c in row]
        finally:
            book.close()
    else:
        raise ValueError('ファイル形式は .csv または .xlsx に対応しています。')


def read_table(name, data):
    keys = None
    rows = []
    for line, row in enumerate(cells_from_file(name, data), 1):
        if line > MAX_ROWS + 1 or len(row) > MAX_COLS:
            raise ValueError('1ファイルにつき見出しを除く5,000行、60列までです。')
        if any(len(s) > 2048 or re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', s) for s in row):
            raise ValueError(f'{line}行目に長すぎるセルまたは制御文字があります。')
        if line == 1:
            keys = [k.strip() for k in row]
            if len(keys) < 2 or not all(keys) or len(set(keys)) != len(keys):
                raise ValueError('1行目に重複や空欄のない見出しが2列以上必要です。')
            continue
        if not any(s.strip() for s in row):
            continue
        if len(row) > len(keys):
            raise ValueError(f'{line}行目の列数が見出しより多くなっています。')
        rows.append((line, dict(zip(keys, row + [''] * (len(keys) - len(row))))))
    if not rows:
        raise ValueError('見出しの下に明細を1行以上入れてください。')
    return keys, rows


def extract(table, key, price, label=''):
    keys, rows = table
    selected = [key, price] + ([label] if label else [])
    if set(selected) - set(keys) or len(set(selected)) != len(selected):
        raise ValueError('番号・金額・取引先にはそれぞれ異なる列を指定してください。')
    out = []
    for line, row in rows:
        raw = row[key]
        if max(len(raw), len(row[price]), len(row.get(label, ''))) > 120:
            raise ValueError(f'{line}行目の対象列が120文字を超えます。列指定を確認してください。')
        out.append(dict(line=line, raw=raw, id=normalize(raw), source=row[price],
                        value=amount(row[price]), name=row.get(label, '').strip()))
    return out


def reconcile(left, right):
    sides = (left, right)
    totals = [sum(r['value'] for r in side if r['value'] is not None) for side in sides]
    if max(totals) > MAX_TOTAL:
        raise ValueError('金額合計は15桁までです。ファイルを分割してください。')
    invalid = [sum(r['value'] is None for r in side) for side in sides]
    groups = defaultdict(lambda: [[], []])
    for i, records in enumerate(sides):
        for row in records:
            # Unknown identifiers never match another unknown identifier.
            group_key = row['id'] or (i, row['line'])
            groups[group_key][i].append(row)

    items = []
    for inv, pay in groups.values():
        members = inv + pay
        key = members[0]['id']
        a, b = [sum(r['value'] for r in part) if part and all(
            r['value'] is not None for r in part) else None for part in (inv, pay)]
        flags = []
        if not key:
            flags.append('番号不明')
        if len(inv) > 1:
            flags.append('請求重複')
        if any(r['value'] is None for r in members):
            flags.append('金額不明')
        delta = None
        if not flags:
            if not inv:
                flags.append('請求なし')
            elif not pay:
                flags.append('入金未確認')
            else:
                delta = b - a
                flags.append('一致' if delta == 0 else '不足' if delta < 0 else '超過')
        names = list(dict.fromkeys(r['name'] for r in members if r['name']))
        items.append(dict(key=key, name=' / '.join(names[:2]) + (' ほか' if len(names) > 2 else ''),
                          a=a, b=b, diff=delta, status=flags[0], reason='・'.join(flags),
                          hint=' '.join(HELP[x] for x in flags), inv=inv, pay=pay))
    items.sort(key=lambda i: i['status'] == '一致')
    count = sum(x['status'] != '一致' for x in items)
    return dict(items=items, totals=totals, invalid=invalid, counts=[len(s) for s in sides],
                pending=count, gap=None if any(invalid) else totals[1]-totals[0])
