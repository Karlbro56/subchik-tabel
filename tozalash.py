# -*- coding: utf-8 -*-
"""Claude yasagan tabelni yakuniy pardozlash (har safar avtomatik ishlaydi).

1) Har blokning tashqi chegarasi qalin (medium) qilinadi.
2) Ma'lumot qatorlariga biroz bo'sh joy (balandlik) qo'shiladi.
3) Formulalarning natijasi faylga yozib qo'yiladi: Telegramdan yuklangan fayl
   "Himoyalangan ko'rinish"da ochilganda ham Итого va № bo'sh ko'rinmaydi.

Ishlatish: python tozalash.py <fayl.xlsx>
"""
import re
import sys
import zipfile
import shutil
import os

import openpyxl
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

PADDING = 14          # ma'lumot qatoriga qo'shiladigan bo'sh joy (pt)
GAP_HEIGHT = 30       # bloklar orasidagi bo'sh qator balandligi
MEDIUM = Side(style='medium', color='000000')
THIN = Side(style='thin', color='000000')


def find_sheet(wb):
    for ws in wb.worksheets:
        if 'субподряд' in ws.title.lower():
            return ws
    return wb.worksheets[-1]


def blocks(ws):
    """[(header_row, itogo_row, last_col)] ro'yxati."""
    out = []
    head = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.strip() == '№':
            head = r
        elif isinstance(v, str) and v.strip().lower() == 'итого' and head:
            last = 1
            for c in range(2, ws.max_column + 1):
                if ws.cell(head + 1, c).value not in (None, ''):
                    last = c
            out.append((head, r, last))
            head = None
    return out


def frame(ws, r0, r1, c0, c1):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            cell = ws.cell(r, c)
            b = cell.border
            left = MEDIUM if c == c0 else (b.left if b.left.style else THIN)
            right = MEDIUM if c == c1 else (b.right if b.right.style else THIN)
            top = MEDIUM if r == r0 else (b.top if b.top.style else THIN)
            bottom = MEDIUM if r == r1 else (b.bottom if b.bottom.style else THIN)
            cell.border = Border(left=left, right=right, top=top, bottom=bottom)


def style_pass(path):
    wb = openpyxl.load_workbook(path)
    ws = find_sheet(wb)
    bl = blocks(ws)
    for head, itogo, last in bl:
        frame(ws, head, itogo, 1, last)
        # sarlavha qatorlari bilan ma'lumot orasini ham qalin ajratamiz
        for c in range(1, last + 1):
            cell = ws.cell(head + 1, c)
            b = cell.border
            cell.border = Border(left=b.left, right=b.right, top=b.top, bottom=MEDIUM)
            cell = ws.cell(itogo, c)
            b = cell.border
            cell.border = Border(left=b.left, right=b.right, top=MEDIUM, bottom=b.bottom)
        for r in range(head + 2, itogo):
            h = ws.row_dimensions[r].height or 60
            ws.row_dimensions[r].height = min(409, h + PADDING)
        if ws.cell(itogo + 1, 1).value in (None, ''):
            ws.row_dimensions[itogo + 1].height = GAP_HEIGHT
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return ws.title, len(bl)


# ---------- formulalar natijasini XML ga yozish ----------

def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def evaluate(ws):
    """{ 'D23': 486.0, 'A6': 2.0, ... } - faqat SUM va A+1 ko'rinishlari."""
    cache = {}

    def val(ref):
        ref = ref.replace('$', '')
        if ref in cache:
            return cache[ref]
        v = ws[ref].value
        if isinstance(v, str) and v.startswith('='):
            res = calc(v[1:])
        else:
            res = num(v) if isinstance(v, (int, float)) else (num(v) if isinstance(v, str) and re.fullmatch(r'\s*-?\d+(\.\d+)?\s*', v) else 0.0)
        cache[ref] = res
        return res

    def rng(a, b):
        c0, r0 = re.match(r'\$?([A-Z]+)\$?(\d+)', a).groups()
        c1, r1 = re.match(r'\$?([A-Z]+)\$?(\d+)', b).groups()
        tot = 0.0
        for c in range(column_index_from_string(c0), column_index_from_string(c1) + 1):
            for r in range(int(r0), int(r1) + 1):
                tot += val(f'{get_column_letter(c)}{r}')
        return tot

    def calc(expr):
        e = expr.strip()
        m = re.fullmatch(r'SUM\(([^)]*)\)', e, re.I)
        if m:
            tot = 0.0
            for part in m.group(1).split(','):
                part = part.strip()
                if ':' in part:
                    a, b = part.split(':')
                    tot += rng(a, b)
                elif part:
                    tot += val(part)
            return tot
        tokens = re.findall(r'[+-]?\s*(\$?[A-Z]+\$?\d+|\d+(?:\.\d+)?)', e)
        if tokens and re.fullmatch(r'\s*(?:[+-]?\s*(?:\$?[A-Z]+\$?\d+|\d+(?:\.\d+)?)\s*)+', e):
            tot = 0.0
            for t in re.finditer(r'([+-]?)\s*(\$?[A-Z]+\$?\d+|\d+(?:\.\d+)?)', e):
                sign = -1 if t.group(1) == '-' else 1
                x = t.group(2)
                tot += sign * (num(x) if re.fullmatch(r'\d+(\.\d+)?', x) else val(x))
            return tot
        return None

    out = {}
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith('='):
                res = calc(v[1:])
                if res is not None:
                    out[cell.coordinate] = res
    return out


def sheet_xml_path(z, title):
    wbx = z.read('xl/workbook.xml').decode('utf-8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    for m in re.finditer(r'<sheet\b[^>]*>', wbx):
        tag = m.group(0)
        name = re.search(r'name="([^"]*)"', tag).group(1)
        name = (name.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')
                .replace('&quot;', '"').replace('&apos;', "'"))
        if name == title:
            rid = re.search(r'r:id="([^"]*)"', tag).group(1)
            rel = re.search(r'<Relationship\b[^>]*Id="%s"[^>]*>' % re.escape(rid), rels).group(0)
            target = re.search(r'Target="([^"]*)"', rel).group(1)
            target = target.lstrip('/')
            return target if target.startswith('xl/') else 'xl/' + target
    return None


def fmt(x):
    return str(int(x)) if float(x).is_integer() else repr(x)


def inject_values(path, title, values):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as z:
        target = sheet_xml_path(z, title)
        xml = z.read(target).decode('utf-8')

        def fix(m):
            attrs, inner = m.group(1), m.group(2)
            ref = re.search(r'\br="([A-Z]+\d+)"', attrs)
            if not ref or ref.group(1) not in values or '<f' not in inner:
                return m.group(0)
            attrs2 = re.sub(r'\s+t="[^"]*"', '', attrs)
            f = re.search(r'<f\b[^>]*/>|<f\b[^>]*>.*?</f>', inner, re.S).group(0)
            return f'<c{attrs2}>{f}<v>{fmt(values[ref.group(1)])}</v></c>'

        xml2 = re.sub(r'<c\b([^>]*?)(?<!/)>(.*?)</c>', fix, xml, flags=re.S)
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as out:
            for item in z.infolist():
                data = xml2.encode('utf-8') if item.filename == target else z.read(item.filename)
                out.writestr(item, data)
    shutil.move(tmp, path)


def main(path):
    title, n = style_pass(path)
    wb = openpyxl.load_workbook(path)
    ws = wb[title]
    values = evaluate(ws)
    inject_values(path, title, values)
    itogo = []
    objs = []
    for head, it, last in blocks(ws):
        for c in range(2, last + 1, 3):
            ref = f'{get_column_letter(c)}{it}'
            if ref in values:
                itogo.append(int(values[ref]))
                name = str(ws.cell(head, c).value or '').strip()
                name = re.sub(r'^Проект\s+', '', name)
                objs.append([name, int(values[ref])])
    print(f'OK: {n} blok, {len(values)} formula, Итого: {itogo}, jami {sum(itogo)}')
    import json
    print('JSON:' + json.dumps(objs, ensure_ascii=False))


if __name__ == '__main__':
    main(os.path.abspath(sys.argv[1]))
