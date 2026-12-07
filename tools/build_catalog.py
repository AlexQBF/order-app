#!/usr/bin/env python3
"""Собирает public/catalog.json из выгрузки таблицы «База товаров» (.xlsx).

Запуск: python3 tools/build_catalog.py путь/к/файлу.xlsx [--opt]
Берутся листы «Склад» (товары, цены, остатки) и «Соответствия» (бренд, линейка и вкус своих брендов).
Закупочная цена, себестоимость и минимальная цена в каталог не попадают.
Оптовая цена попадает только с ключом --opt.
"""
import json, re, sys, collections, datetime
import openpyxl

OWN = {"deus", "хулиган", "spectrum", "kraken", "satyr", "original virginia", "morpheus"}
GOODS = {"Аксессуары", "Чаша", "Кальян", "Coal"}
NICE = {"NaШ": "NaШ", "OverDose": "Overdose", "weekly mix": "Weekly Mix", "С ХМ Kraken 30": "Kraken"}
HOMO = str.maketrans("аеосрхукмтвнАЕОСРХУКМТВН", "aeocpxykmtbhAEOCPXYKMTBH")
W = r"(\d+)\s*(?:гр|г|gr|g)\b\.?"

def norm(s):
    return re.sub(r"[^a-z0-9а-я]+", " ", str(s).translate(HOMO).lower().replace("ё", "е")).strip()

def nice(s):
    s = s.strip()
    if s in NICE: return NICE[s]
    return s.title() if s.isupper() and len(s) > 3 else s

def strip_w(s):
    s = re.sub(W, " ", s, flags=re.I)
    return re.sub(r"\s+", " ", re.sub(r"\s\d{2,3}\s*$", " ", s + " ")).strip()

def num(v):
    try: return float(v or 0)
    except Exception: return 0.0

def flavor_of(name, drop, g):
    s = re.sub(r"Табак для кальяна|Кальянная смесь|ПЭТ|\(ВЭД\)|с ароматом", " ", name, flags=re.I)
    s = re.sub(W, " ", s, flags=re.I)
    out = []
    for w in s.split():
        n = norm(w)
        if n and all(t in drop for t in n.split()): continue
        if g and re.fullmatch(r"\D*%d\D*" % g, w): continue
        out.append(w)
    s = " ".join(out).strip(" /–—-.,")
    m = re.fullmatch(r"\((.+)\)", s)
    if m and "(" not in m.group(1): s = m.group(1)
    s = re.sub(r"\s+", " ", s).strip(" /–—-.,")
    if s.isupper() and len(s) > 4: s = s.capitalize()
    return s

def main():
    src = sys.argv[1]; with_opt = "--opt" in sys.argv
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    rows = list(wb["Склад"].iter_rows(values_only=True)); H = rows[0]
    stock = [dict(zip(H, r)) for r in rows[1:] if r[3]]
    match = {}
    if "Соответствия" in wb.sheetnames:
        m = list(wb["Соответствия"].iter_rows(values_only=True)); MH = m[0]
        for r in m[1:]:
            d = dict(zip(MH, r))
            if d.get("ID склада") and d.get("Вкус в каталоге") and d.get("Как найдено") not in (None, "не найдено"):
                match[d["ID склада"]] = d
    groups = collections.OrderedDict(); skipped = 0
    for r in stock:
        top = r["Папка верхняя"]
        if not top: skipped += 1; continue
        name = str(r["Название"]).strip()
        rrc = int(round(num(r["Цена продажи РРЦ"]))); opt = int(round(num(r["Оптовая цена"]))) if with_opt else 0
        st = max(0, min(20, int(num(r["Доступно"]))))
        code = str(r["Код"] or r["ID"])
        if top in GOODS:
            key = ("a", top, name)
            groups.setdefault(key, {"b": top, "l": "", "f": name, "own": 0, "k": "a", "alt": "", "p": []})["p"].append([0, rrc, opt, st, code])
            continue
        sub = str(r["Папка товара"] or top)
        g = int(num(r["Вес"]))
        if not g:
            mm = re.search(W, sub + " " + name, flags=re.I) or re.search(r"\s(\d{2,3})\s*$", sub)
            g = int(mm.group(1)) if mm else 0
        brand = nice(strip_w(top)); alt = ""
        for pre in ("Palitra", "Sebero", "BRUSKO", "CHABA MIX"):
            if brand.startswith(pre + " "): brand = nice(pre)
        bn = norm(brand)
        # бренд — первые слова папки, совпадающие с началом папки товара
        subc = strip_w(sub)
        d = match.get(r["ID"])
        if d:
            brand, line, flav = str(d["Бренд"]), str(d["Линейка"] or ""), str(d["Вкус в каталоге"])
            alt = str(d.get("Другое название") or "")
            if norm(line) in {norm("стандартная"), norm("основная"), norm(brand)}: line = ""
        else:
            btoks = set(bn.split())
            subc = re.sub(r"\([^)]*\)?", " ", subc)
            line = " ".join(w for w in subc.split() if not all(t in btoks for t in norm(w).split())).strip(" /-()")
            line = nice(line)
            flav = flavor_of(name, btoks | set(norm(subc).split()), g) or name
        own = 1 if norm(brand) in {norm(x) for x in OWN} else 0
        key = ("t", norm(brand), norm(line), norm(flav))
        it = groups.setdefault(key, {"b": brand, "l": line, "f": flav, "own": own, "k": "t", "alt": alt, "p": []})
        it["p"].append([g, rrc, opt, st, code])
    items = []
    for it in groups.values():
        best = {}
        for p in sorted(it["p"], key=lambda p: (p[0], -p[3], -p[1])):
            best.setdefault(p[0], p)
        it["p"] = list(best.values())
        items.append([it["b"], it["l"], it["f"], it["own"], it["k"], it["p"], it["alt"]])
    def order(x):
        return (0 if x[3] else 2 if x[4] == "a" else 1, norm(x[0]), norm(x[1]), norm(x[2]))
    items.sort(key=order)
    out = {"date": datetime.date.today().strftime("%d.%m.%Y"), "opt": with_opt, "items": items}
    json.dump(out, open("public/catalog.json", "w", encoding="utf8"), ensure_ascii=False, separators=(",", ":"))
    packs = sum(len(i[5]) for i in items)
    print("товаров на складе:", len(stock), "| пропущено без папки:", skipped, "| карточек:", len(items), "| фасовок:", packs)

if __name__ == "__main__":
    main()
