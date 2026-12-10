"""
parse_combat_path_table.py — боевой путь из таблицы автора «БОЕВОЙ_ПУТЬ.doc».

Декабрь 2026: раздел «Боевой путь» собирается заново из готовой таблицы, а
не из 276 событий, вытащенных когда-то из очерка (в них было много ошибок,
страница была скрыта). Таблица — пять разделов, у каждой строки фронт,
место / операция / маршрут, даты «с — по», сутки, километры:

  rest     Формирование, доукомплектование, отдых, расформирование
  defense  В оборонительных боях
  offense  В наступательных боях (стратегические операции)
  march    Марш в пешем порядке
  rail     Марш по железной дороге

Всё переносится как есть; от себя добавляются только координаты мест для
карты (geo, по названиям — frontend/combat-path-data/combat-path-geo.json).

Запуск (.doc сначала перевести в .docx, например LibreOffice):
  python parse_combat_path_table.py --docx БОЕВОЙ_ПУТЬ.docx \
      --geo ../frontend/combat-path-data/combat-path-geo.json --out ../frontend/combat-path-data/combat-path.json
"""

import argparse
import json
import re
from datetime import date

import docx

KINDS = ['rest', 'defense', 'offense', 'march', 'rail']
KIND_TITLES = {
    'rest': 'Формирование, доукомплектование, отдых, расформирование',
    'defense': 'В оборонительных боях',
    'offense': 'В наступательных боях',
    'march': 'Марш в пешем порядке',
    'rail': 'Марш по железной дороге',
}


def text(cell):
    return ' '.join(' '.join(cell.text.split('\n')).split())


def row_cells(row):
    """Ячейки строки без повторов объединённых клеток."""
    out, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            continue
        seen.add(id(c._tc))
        out.append(text(c))
    return out


def parse_date(s):
    m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{2,4})', s or '')
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    y = y + 1900 if y < 100 else y
    return date(y, mo, d).isoformat()


def num(s):
    s = re.sub(r'\s+', '', s or '')
    return int(s) if s.isdigit() else None


def split_route(route):
    """«Ст. Старица – Максимово – Фролихино» → ['Старица', 'Максимово', 'Фролихино']."""
    parts = re.split(r'\s*[–—-]\s+|\s+[–—-]\s*|\s*–\s*', route)
    out = []
    for p in parts:
        p = re.sub(r'^\s*(ст\.|станция)\s*', '', p.strip(), flags=re.I)
        p = re.sub(r'\s*\(.*?\)\s*', ' ', p).strip(' .,')
        if p:
            out.append(p)
    return out


def parse(path):
    doc = docx.Document(path)
    rows = []
    for kind, table in zip(KINDS, doc.tables):
        for r in table.rows:
            c = row_cells(r)
            joined = ' '.join(c)
            if not re.search(r'\d{1,2}\.\d{1,2}\.\d{2}', joined):
                continue                      # шапка или «ИТОГО»
            dates = [x for x in c if re.fullmatch(r'\d{1,2}\.\d{1,2}\.\d{2,4}\s*г?\.?', x)]
            i = c.index(dates[0])
            tail = c[i + len(dates):]
            item = {
                'kind': kind,
                'date_from': parse_date(dates[0]),
                'date_to': parse_date(dates[-1]),
                'days': num(tail[0]) if tail else None,
                'km': num(tail[1]) if len(tail) > 1 else None,
            }
            head = c[:i]
            if kind == 'rest':
                item.update(front=head[0], place=head[1])
            elif kind == 'defense':
                item.update(front=head[0], place=head[1], settlements=head[2] if len(head) > 2 else None)
            elif kind == 'offense':
                item.update(front=head[0], operation=head[1])
            elif kind == 'march':
                item.update(territory=head[0], route=head[1], stops=split_route(head[1]))
            elif kind == 'rail':
                item.update(route=head[0], stops=split_route(head[0]))
            rows.append(item)

        # «ИТОГО» из таблицы — как есть, для сверки и показа
    totals = {}
    for kind, table in zip(KINDS, doc.tables):
        last = row_cells(table.rows[-1])
        nums = [num(x) for x in last if num(x) is not None]
        totals[kind] = {'days': nums[0] if nums else None, 'km': nums[1] if len(nums) > 1 else None}
    return rows, totals


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--docx', required=True)
    ap.add_argument('--geo', help='координаты мест: {название: [lat, lng]}')
    ap.add_argument('--out', required=True)
    args = ap.parse_args()

    rows, totals = parse(args.docx)
    geo = json.load(open(args.geo, encoding='utf-8')) if args.geo else {}
    for r in rows:
        names = r.get('stops') or [geo_key(r)]
        # Одна операция дважды (Венская: Венгрия, потом сама Вена) — точку
        # можно задать по дате: «название|YYYY-MM-DD».
        names = [f"{n}|{r['date_from']}" if f"{n}|{r['date_from']}" in geo else n for n in names]
        r['points'] = [{'name': n.split('|')[0], 'lat': geo[n][0], 'lng': geo[n][1],
                        'approx': bool(len(geo[n]) > 2 and geo[n][2])}
                       for n in names if n in geo]

    # Сверка с «ИТОГО» таблицы: сумма суток по строкам.
    for k in KINDS:
        s = sum(r['days'] or 0 for r in rows if r['kind'] == k)
        print(f"{KIND_TITLES[k]}: строк {sum(1 for r in rows if r['kind'] == k)}, "
              f"суток {s} (ИТОГО в таблице {totals[k]['days']})")

    rows.sort(key=lambda r: (r['date_from'], r['date_to']))
    out = {'source': 'БОЕВОЙ_ПУТЬ.doc', 'kinds': KIND_TITLES, 'totals': totals, 'rows': rows}
    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    missing = sorted({geo_key(r) for r in rows if not r.get('stops') and geo_key(r) not in geo}
                     | {n for r in rows for n in r.get('stops', []) if n not in geo})
    print(f'Строк: {len(rows)}; мест без координат: {len(missing)}')
    for n in missing:
        print('  ', n)


def geo_key(r):
    """Место для точки на карте: город из «Московская область, г. Коломна», первый
    населённый пункт из «Ржев, Галахово», операция — по своему названию."""
    if r['kind'] == 'rest':
        m = re.search(r'(?:г\.|с\.)\s*(.+)$', r['place'])
        return m.group(1).strip() if m else r['place'].split(',')[-1].strip()
    if r['kind'] == 'defense':
        s = r.get('settlements') or r['place']
        return s.split(',')[0].strip()
    if r['kind'] == 'offense':
        return r['operation']
    return None


if __name__ == '__main__':
    main()
