import openpyxl, json, re, sys
src, out = sys.argv[1], sys.argv[2]
ws = openpyxl.load_workbook(src, data_only=True).worksheets[0]
menu = []
for r in list(ws.iter_rows(values_only=True))[1:]:
    p = re.sub(r'\D', '', str(r[13] or ''))
    if r[2] and p:
        menu.append({"c": r[1], "n": r[2], "p": int(p)})
wb = ws.parent
for c, t in list(wb['기타 메뉴·안내'].iter_rows(values_only=True))[1:]:
    m = re.match(r'(.+?)\s+([\d.]+%\s+)?(\d+ml\s+)?(\d{1,3},\d{3})\s*$', t or '')
    if c != '안내' and m:  # 양조장명·설명 줄은 가격이 없어 자동 제외
        menu.append({"c": c, "n": (re.sub(r'\s+', ' ', m[1]).strip() + ' ' + (m[3] or '')).strip(), "p": int(m[4].replace(',', '')), "f": 1})
html = open(sys.argv[3], encoding='utf-8').read().replace('__MENU__', json.dumps(menu, ensure_ascii=False))
open(out, 'w', encoding='utf-8').write(html)
print(len(menu), 'items')
