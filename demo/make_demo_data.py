"""Генератор полностью вымышленных данных. Не использует рабочие выгрузки или статистику.
Производители — Завод 1…12; география, организации, модели и идентификаторы синтетические.
Годы 2031–2046 — условная демонстрационная шкала, не период рабочих наблюдений.
"""
import json
import random
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW, DEMO, DICTS = ROOT / "raw", ROOT / "demo", ROOT / "dicts"
RAW.mkdir(exist_ok=True)
rng = random.Random(314159)
np.random.seed(314159)

N_DECL = 2300                       # сколько деклараций (лифтов) сгенерировать
FO = json.loads((DEMO / "regions_fo.json").read_text(encoding="utf-8"))

# ---------- справочники ----------
regions = pd.read_excel(DICTS / "regions.xlsx", sheet_name="Справочник")
region_variants = regions.groupby("регион")["как_в_данных"].apply(list).to_dict()

cities_dict = pd.read_excel(DICTS / "cities.xlsx", sheet_name="Справочник", dtype=str)
city_variants = cities_dict.groupby("город")["как_в_данных"].apply(list).to_dict()
goroda = pd.read_excel(DICTS / "cities.xlsx", sheet_name="Города")
goroda = goroda[(goroda["надёжно"] == "да") & goroda["регион"].map(FO).isin(
    ["Округ 1", "Округ 2", "Округ 3", "Округ 4", "Округ 5", "Округ 6",
     "Округ 7", "Округ 8"])].head(220).reset_index(drop=True)
city_w = 1 / np.sqrt(np.arange(1, len(goroda) + 1))           # крупные города встречаются чаще

man = pd.read_excel(DICTS / "manufacturers.xlsx", sheet_name="Справочник")
man_variants = man.groupby("группа")["изготовитель"].apply(list).to_dict()

codes = pd.read_excel(DICTS / "organs.xlsx", sheet_name="Коды", dtype=str)
codes = codes[(codes["применять"] == "да") & ~codes["код"].str.startswith("РА")].reset_index(drop=True)
organ_names = pd.read_excel(DICTS / "organs.xlsx", sheet_name="Названия", dtype=str)
organ_names = organ_names.groupby("код")["как_в_данных"].apply(list).to_dict()

# ---------- выдуманные группы производителей (веса случайные, не рынок) ----------
GROUPS = {'Завод 1': {'w': [8, 10], 'country': 'Страна 1', 'models': ['ДЕМО-01-01', 'ДЕМО-01-02', 'ДЕМО-01-03']}, 'Завод 2': {'w': [11, 5], 'country': 'Страна 2', 'models': ['ДЕМО-02-01', 'ДЕМО-02-02', 'ДЕМО-02-03']}, 'Завод 3': {'w': [5, 20], 'country': 'Страна 3', 'models': ['ДЕМО-03-01', 'ДЕМО-03-02', 'ДЕМО-03-03']}, 'Завод 4': {'w': [11, 21], 'country': 'Страна 4', 'models': ['ДЕМО-04-01', 'ДЕМО-04-02', 'ДЕМО-04-03']}, 'Завод 5': {'w': [11, 18], 'country': 'Страна 5', 'models': ['ДЕМО-05-01', 'ДЕМО-05-02', 'ДЕМО-05-03']}, 'Завод 6': {'w': [7, 7], 'country': 'Страна 6', 'models': ['ДЕМО-06-01', 'ДЕМО-06-02', 'ДЕМО-06-03']}, 'Завод 7': {'w': [20, 21], 'country': 'Страна 7', 'models': ['ДЕМО-07-01', 'ДЕМО-07-02', 'ДЕМО-07-03']}, 'Завод 8': {'w': [25, 3], 'country': 'Страна 8', 'models': ['ДЕМО-08-01', 'ДЕМО-08-02', 'ДЕМО-08-03']}, 'Завод 9': {'w': [8, 18], 'country': 'Страна 1', 'models': ['ДЕМО-09-01', 'ДЕМО-09-02', 'ДЕМО-09-03']}, 'Завод 10': {'w': [18, 20], 'country': 'Страна 2', 'models': ['ДЕМО-10-01', 'ДЕМО-10-02', 'ДЕМО-10-03']}, 'Завод 11': {'w': [6, 7], 'country': 'Страна 3', 'models': ['ДЕМО-11-01', 'ДЕМО-11-02', 'ДЕМО-11-03']}, 'Завод 12': {'w': [27, 12], 'country': 'Страна 4', 'models': ['ДЕМО-12-01', 'ДЕМО-12-02', 'ДЕМО-12-03']}}
COUNTRY_FULL = {f"Страна {i}": f"Страна {i}" for i in range(1, 9)}
COUNTRY_ADDR = {f"Страна {i}": f"Страна {i}, Демоград {i}, ул. Демонстрационная, д. {i}" for i in range(1, 9)}

FIRST = ["Иван", "Сергей", "Алексей", "Андрей", "Дмитрий", "Ольга", "Елена", "Наталья", "Михаил", "Павел", "Татьяна"]
LAST_M = ["Демидов", "Примеров", "Тестов", "Образцов", "Шаблонов", "Условнов", "Пробный", "Макетов"]
PATR_M = ["Иванович", "Петрович", "Сергеевич", "Андреевич", "Олегович"]
STREETS = ["ул. Демонстрационная", "ул. Примерная", "пр-т Тестовый", "ул. Образцовая", "пер. Условный"]


def fio():
    first = rng.choice(FIRST)
    female = first in ("Ольга", "Елена", "Наталья", "Татьяна")
    last, patr = rng.choice(LAST_M), rng.choice(PATR_M)
    if female:
        last = last[:-2] + "ая" if last.endswith("ый") else last + "а"
        patr = patr.replace("ович", "овна").replace("евич", "евна")
    return last, first, patr


# ---------- выдуманные фирмы-заявители (монтажные организации) ----------
firms = []
for i in range(1, 61):
    c = goroda.iloc[np.random.choice(len(goroda), p=city_w / city_w.sum())]
    s, f, p = fio()
    firms.append(dict(
        name=f'ООО "Лифт-Демо {i:02d}"', city=c["город"], region=c["регион"],
        inn=f"00{rng.randrange(10**7, 10**8)}", ogrn=f"10{rng.randrange(10**10, 10**11)}",
        addr=f"{rng.randrange(100000, 699999)}, {c['регион']}, г. {c['город']}, {rng.choice(STREETS)}, д. {rng.randint(1, 99)}",
        surname=s, first=f, patr=p,
        phone=f"+7 000{rng.randrange(10**6, 10**7)}" if rng.random() < 0.65 else None,
        email=f"lift-demo-{i:02d}@example.com" if rng.random() < 0.5 else None,
        weight=rng.paretovariate(1.3),
    ))
fw = np.array([f["weight"] for f in firms]); fw /= fw.sum()

YEARS = list(range(2031, 2047))
year_w = np.array([rng.randint(15, 60) for _ in YEARS], dtype=float)
year_w /= year_w.sum()
seq = {}


def number(year, code):
    seq[code] = seq.get(code, 0) + rng.randint(1, 40)
    n = seq[code]
    letter = rng.choice("АВ")
    if year == 2031:
        return f"ДЕМО.{code}.{letter}.{n:05d}"
    if year <= 2033:
        return f"ДЕМО.{code}.{letter}.{n:05d}"
    if year <= 2039:
        return f"ДЕМО.{code}.{letter}.{n:05d}"
    return f"ДЕМО.{code}.{letter}.{n:05d}/{str(year)[2:]}"


# ---------- сами декларации («истина») ----------
rows = []
for k in range(N_DECL):
    year = int(np.random.choice(YEARS, p=year_w))
    d = date(year, 1, 1) + timedelta(days=rng.randrange(365 if year < 2046 else 290))
    firm = firms[np.random.choice(len(firms), p=fw)]
    gnames = list(GROUPS)
    gw = np.array([GROUPS[g]["w"][0] + (GROUPS[g]["w"][1] - GROUPS[g]["w"][0]) * (year - 2031) / 15 for g in gnames])
    group = str(np.random.choice(gnames, p=gw / gw.sum()))
    gi = GROUPS[group]
    # город установки: обычно город фирмы, иногда соседний
    if rng.random() < 0.8:
        city, region = firm["city"], firm["region"]
    else:
        c = goroda.iloc[np.random.choice(len(goroda), p=city_w / city_w.sum())]
        city, region = c["город"], c["регион"]
    ra = year >= 2040 and rng.random() < 0.35
    oc = None if ra else codes.iloc[rng.randrange(len(codes))]
    code = f"РА0{rng.randint(1, 4)}" if ra else oc["код"]
    purpose = rng.choices(["Пассажирский", "Грузовой", "Грузопассажирский", "Больничный", "Малый грузовой"],
                          [80, 7, 5, 5, 3])[0]
    rows.append(dict(
        year=year, date=d, number=number(year, code), code=code, ra=ra,
        organ=None if ra else rng.choice(organ_names.get(code, [oc["орган"]])),
        organ_addr=None if ra else oc["адрес_органа"],
        firm=firm, group=group, manufacturer=rng.choice(man_variants[group]), country=gi["country"],
        model=rng.choice(gi["models"]), zn=f"{rng.randint(1000, 99999)}" if rng.random() < 0.9 else f"{rng.randint(10, 99)}-{rng.randint(100, 999)}",
        load=rng.choices([400, 630, 1000, 1600, 2000, 320, 450, 800, 1275, 3200], [30, 35, 15, 6, 3, 3, 2, 3, 2, 1])[0],
        speed=rng.choices([1.0, 1.6, 1.75, 2.0, 2.5, 0.5], [55, 25, 6, 8, 3, 3])[0],
        purpose=purpose, mr=rng.choices(["MR", "MRL"], [70, 30])[0],
        city=city, region=region, street=f"{rng.choice(STREETS)}, д. {rng.randint(1, 150)}",
        modern=rng.random() < 0.06,
        status=rng.choices(["Действует", "Прекращен", "Архивный"],
                           [max(5, (year - 2031) * 7), 30, 10 if year < 2035 else 2])[0],
    ))
T = pd.DataFrame(rows).sort_values("date").reset_index(drop=True)

# ---------- превращаем «истину» в грязные строки выгрузок ----------
def maybe(v, p_empty):
    """Значение или пропуск с вероятностью p_empty."""
    return None if rng.random() < p_empty else v

def v_region(r):
    return rng.choice(region_variants.get(r, [r]))

def v_city(c):
    x = rng.random()
    if x < 0.08:
        return None                       # пусто — город потом достанем из адреса
    if x < 0.10:
        return "-"
    return rng.choice(city_variants.get(c, [c]))

def v_speed(s):
    x = rng.random()
    if x < 0.03:                          # Excel превратил «1,6» в дату или дробь
        return {1.6: "1/6", 2.5: "2/5", 0.5: "0/5", 1.0: "до 1,0", 1.75: "1975-01-01 00:00:00"}.get(s, str(s))
    if x < 0.05:
        return None
    return str(s).replace(".", ",") if rng.random() < 0.5 else str(s)

def v_status(r):
    s = r.status
    return rng.choice([s, s.upper(), s.lower(), f" {s} "])

def lift_text(r, zn=False, mr=False):
    if rng.random() < 0.03:
        return None
    t = f"Лифт {r.purpose.lower()}, г/п {r.load} кг, скорость {str(r.speed).replace('.', ',')} м/с"
    if zn and r.year >= 2033 and rng.random() < 0.35:
        t += f", заводской № {r.zn}"
    if mr and rng.random() < 0.25:
        t += ", с машинным помещением" if r.mr == "MR" else ", без машинного помещения"
    return t

def addr_install(r):
    return f"{v_region(r.region)}, г. {r.city}, {r.street}"

def raw_date(r, src):
    if src == "b" and rng.random() < 0.01:
        return r.date.strftime("%d.%m.%Y")      # текст вместо даты — год восстановим из номера
    return pd.Timestamp(r.date)

def base_common(r, src):
    return {
        "Номер декларации": r.number, "Дата декларации": raw_date(r, src), "Заявитель": r.firm["name"],
        "Изготовитель": r.manufacturer, "Грузоподъемность": r.load if rng.random() > 0.03 else None,
        "Скорость": v_speed(r.speed), "Адрес установки": addr_install(r), "Город": v_city(r.city),
        "Регион": v_region(r.region) if rng.random() > 0.03 else None, "Производитель агрегированный": r.group,
        "Актуальность декларации": v_status(r) if rng.random() > 0.08 else None, "Орган по сертификации": r.organ if rng.random() > 0.4 else None,
        "Зоны источника": "zone-" + FO.get(r.region, "?")[:3],
    }


sheets = {}
# 1) лист «2031-2039 база» — все годы до 2039, но в работу идёт только 2031
s = []
for r in T[T.year <= 2039].itertuples():
    d = base_common(r, "a")
    s.append([d[k] for k in ["Номер декларации", "Дата декларации", "Заявитель", "Изготовитель"]] +
             [maybe(COUNTRY_ADDR[r.country], 0.2), maybe(r.firm["addr"], 0.15), lift_text(r), r.model if r.year == 2031 else None,
              r.zn if r.year == 2031 and rng.random() < 0.1 else None, r.country.upper() if rng.random() < 0.7 else None] +
             [d[k] for k in ["Грузоподъемность", "Скорость", "Адрес установки", "Город", "Регион",
                             "Производитель агрегированный", "Актуальность декларации", "Орган по сертификации", "Зоны источника"]])
sheets["2031-2039 база"] = (["Номер декларации", "Дата декларации", "Заявитель", "Изготовитель", "Адрес", "Адрес", "Тип",
                             "Модель", "Заводской номер", "Страна изготовитель", "Грузоподъемность", "Скорость",
                             "Адрес установки", "Город", "Регион", "Производитель агрегированный",
                             "Актуальность декларации", "Орган по сертификации", "Зоны источника"], s)

# 2) листы по годам 2032–2037: у каждого года свой набор и порядок колонок
LAYOUT = {
    2032: ["Адрес", "Адрес", "Тип", "Столбец1", "Фактический адрес"],
    2033: ["Адрес", "Адрес", "Тип", "Машинное помещение", "Фактический адрес"],
    2034: ["Адрес", "Адрес", "Тип", "Столбец1", "Фактический адрес"],
    2035: ["Адрес", "Адрес", "Информация о лифте", "Столбец1", "Адрес"],
    2036: ["Адрес", "Адрес.1", "Информация о лифте", "Столбец1", "Адрес.1"],
    2037: ["Адрес", "Адрес2", "Информация о лифте", "Грузоподъёмность", "Адрес3"],
}
for y, extra in LAYOUT.items():
    common = ["Номер декларации", "Дата декларации", "Заявитель", "Изготовитель", "Грузоподъемность", "Скорость",
              "Адрес установки", "Город", "Регион", "Производитель агрегированный", "Актуальность декларации",
              "Орган по сертификации", "Зоны источника"]
    head = [("город" if c == "Город" else "регион" if c == "Регион" else c) if y == 2037 else c for c in common] + extra
    s = []
    for r in T[T.year == y].itertuples():
        d = base_common(r, "a")
        man_a, app_a = maybe(COUNTRY_ADDR[r.country], 0.2), maybe(r.firm["addr"], 0.15)
        first, second = (app_a, man_a) if y in (2035, 2037) else (man_a, app_a)
        mr = r.mr if rng.random() < 0.5 else None
        s.append([d[c] for c in common] + [first, second, lift_text(r, zn=True, mr=True), mr,
                                           r.organ_addr if rng.random() < 0.6 else None])
    sheets[str(y)] = (head, s)

# 3) свод по годам и группам (как в старом файле) — для сверки в 06_check
svod_src = pd.concat([
    T[T.year == 2031].assign(g=T.group),
    T[(T.year >= 2032) & (T.year <= 2039)].assign(g=T.group),
])
piv = pd.crosstab(svod_src.year, svod_src.g)
piv["Завод 2 вариант"] = 0; piv["Завод 3 вариант"] = 0; piv["(пусто)"] = 0
move = (piv.index >= 2038)
piv.loc[move, "Завод 2 вариант"] = piv.loc[move, "Завод 2"] // 3          # в 2038–19 часть Завод 2а записана как Завод 2 вариант
piv.loc[move, "Завод 2"] -= piv.loc[move, "Завод 2 вариант"]
piv["Общий итог"] = piv.drop(columns=["Завод 2 вариант", "Завод 3 вариант", "(пусто)"]).sum(axis=1) + piv["Завод 2 вариант"]
svod_rows = [["Свод: количество лифтов по годам и группам производителей (ДЕМО)"], [], [], [], [],
             ["Названия строк"] + list(piv.columns)]
svod_rows += [[int(y)] + [int(v) for v in row] for y, row in zip(piv.index, piv.values)]
sheets["СВОД 2031-2039"] = (None, svod_rows)

# 4) выгрузка А 2037–2039 — другие названия колонок, есть контакты
s = []
for r in T[(T.year >= 2037) & (T.year <= 2039)].itertuples():
    f = r.firm
    ph = None
    if f["phone"] and rng.random() < 0.7:
        p = f["phone"][3:]
        ph = rng.choice([f"8 {p[:3]} {p[3:]}", f"+7{p}", f"8({p[:3]}){p[3:6]}-{p[6:8]}-{p[8:]}"])
    s.append([r.number, pd.Timestamp(r.date), r.year, v_status(r), f["name"].upper() if rng.random() < 0.3 else f["name"],
              f["addr"], r.manufacturer, COUNTRY_ADDR[r.country], r.load, v_speed(r.speed),
              lift_text(r, zn=False, mr=True), addr_install(r), v_city(r.city), v_region(r.region), r.group,
              r.zn if rng.random() < 0.5 else None, "Модернизированный лифт" if r.modern else "Нет",
              "zone-" + FO.get(r.region, "?")[:3],
              (f"{f['surname']}{f['first']}{f['patr']}".upper() if rng.random() < 0.1 else f"{f['surname']} {f['first']} {f['patr']}") if rng.random() < 0.8 else None,
              ph, f["email"] if rng.random() < 0.7 else None])
sheet_a2 = (["Номер", "Дата", "год", "Статус", "Заявитель", "Адрес Заявитель", "Изготовитель", "Адрес Изготовитель",
             "Грузоподъемность", "Скорость", "Тип лифта", "Адрес установки", "Город", "Субъект РФ", "Производители источника",
             "Заводские номера", "Модернизированный лифт/Нет", "Зоны источника", "ФИО", "Телефон", "Email"], s)

# 5) выгрузка Б 2040–2046 — свои названия, нет групп и органов, есть дубли
s = []
for r in T[T.year >= 2040].itertuples():
    f = r.firm
    row = [r.number, raw_date(r, "b"), v_status(r), f["name"], f["addr"], r.manufacturer, COUNTRY_ADDR[r.country],
           r.load, v_speed(r.speed), lift_text(r, zn=True, mr=True), addr_install(r), v_city(r.city), v_region(r.region),
           FO.get(r.region), "да" if r.modern else ("нет" if rng.random() < 0.5 else None),
           None, r.country.upper() if rng.random() < 0.5 else None,
           f"{f['surname']} {f['first']} {f['patr']}" if rng.random() < 0.5 else None]
    s.append(row)
    if r.year == 2042 and rng.random() < 0.05:               # задвоенная выгрузка 2042 года
        s.append(list(row))
    elif rng.random() < 0.01:                                 # «почти копия»: другой формат города
        dup = list(row); dup[11] = (dup[11] or "").upper() or None; s.append(dup)
# декларации, заменённые новыми (старая — «Прекращен заменена на …», новая — та же)
for i in rng.sample(range(len(s)), 15):
    old = list(s[i])
    old[0] = old[0][:-5] + f"{rng.randint(10000, 99999)}"[:2] + old[0][-3:]
    old[2] = f"Прекращен заменена на {s[i][0]}"
    s.append(old)
sheet_b = (["номер декларации", "Дата", "Статус", "Заявитель", "Адрес", "Изготовитель", "Адрес", "Грузоподъемность",
            "Скорость", "Тип лифта", "Адрес установки", "город", "Регион", "Федеральный округ", "модернизация/замена",
            "Импорт признак", "Страна", "ФИО директора"], s)
sprav = goroda.assign(**{"Федеральный округ": goroda["регион"].map(FO)}).rename(columns={"город": "Город", "регион": "Регион"})
sprav = (list(sprav[["Город", "Регион", "Федеральный округ"]].columns),
         sprav[["Город", "Регион", "Федеральный округ"]].values.tolist())


def save(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, (head, data) in sheets.items():
        ws = wb.create_sheet(name)
        if head:
            ws.append(head)
        for row in data:
            ws.append([None if (isinstance(v, float) and np.isnan(v)) else v for v in row])
    wb.save(path)


save(RAW / "source_A_2031-2037.xlsx", sheets)
save(RAW / "source_A_2037-2039.xlsx", {"2037-2039": sheet_a2})
save(RAW / "source_B_2040-2046.xlsx", {"База": sheet_b, "справочник": sprav})

# ---------- выдуманный «реестр» ----------
STATUS_ID = {"Действует": 6, "Прекращен": 14, "Архивный": 1}
reg, cards = [], []
next_id = 7_000_000
for r in T.itertuples():
    p_found = 0.55 if r.year == 2031 else 0.97
    if rng.random() > p_found:
        continue
    next_id += rng.randint(1, 50)
    f = r.firm
    text = (f"Лифт {r.purpose.lower()}, электрический, модель {r.model}, заводской номер {r.zn}, "
            f"грузоподъемность {r.load} кг., скорость {r.speed:g} м/с, "
            f"{'с машинным помещением' if r.mr == 'MR' else 'без машинного помещения'}, "
            f"установленный по адресу: {r.region}, г. {r.city}, {r.street}")
    st = r.status if rng.random() < 0.9 else "Прекращен"
    reg.append(dict(
        id=next_id, number=r.number, declDate=r.date.isoformat(), idStatus=STATUS_ID[st],
        applicantInn=f["inn"] if rng.random() < 0.9 else "", applicantOgrn=f["ogrn"],
        applicantName=f["name"].replace("ООО", "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ").upper(),
        applicantAddress=f["addr"].upper(), manufacterName=r.manufacturer.upper(), manufacterInn="",
        manufacterAddress=COUNTRY_ADDR[r.country].upper(), productFullName=text,
        productIdentificationModel=r.model if rng.random() < 0.6 else "",
        productIdentificationFactoryNumber=(f"заводской номер {r.zn}" if rng.random() < 0.2 else r.zn) if rng.random() < 0.7 else "",
        productIdentificationType=r.purpose.lower(), productOrig=COUNTRY_FULL[r.country],
        group="Лифт смонтированный на объекте"))
    contacts = []
    if f["phone"] and rng.random() < 0.85:
        contacts.append({"idContactType": rng.choice([1, 7]), "value": f["phone"]})
    if f["email"] and rng.random() < 0.85:
        contacts.append({"idContactType": 4, "value": f["email"].upper() if rng.random() < 0.2 else f["email"]})
    cards.append(dict(id=next_id, surname=f["surname"] if rng.random() < 0.95 else "", firstName=f["first"],
                      patronymic=f["patr"], contacts=json.dumps(contacts, ensure_ascii=False)))
# декларации, которых нет в наших выгрузках (реестр всегда шире)
for _ in range(300):
    r = T.iloc[rng.randrange(len(T))]
    next_id += rng.randint(1, 50)
    reg.append(dict(id=next_id, number=number(int(r.year), r.code), declDate=r.date.isoformat(), idStatus=6,
                    applicantInn="", applicantOgrn="", applicantName='ООО "ДРУГАЯ ДЕМО-ФИРМА"', applicantAddress="",
                    manufacterName="", manufacterInn="", manufacterAddress="", productFullName="Лифт пассажирский",
                    productIdentificationModel="", productIdentificationFactoryNumber="",
                    productIdentificationType="пассажирский", productOrig="Страна 1",
                    group="Лифт смонтированный на объекте"))
pd.DataFrame(reg).to_parquet(DEMO / "registry.parquet", index=False)
pd.DataFrame(cards).to_parquet(DEMO / "cards.parquet", index=False)

print(f"готово: деклараций {len(T)}, строк в выгрузках "
      f"{sum(len(v[1]) for k, v in sheets.items() if k != 'СВОД 2031-2039') + len(sheet_a2[1]) + len(sheet_b[1])}, "
      f"в демо-реестре {len(reg)}, карточек {len(cards)}")
