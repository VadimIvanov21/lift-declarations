"""
Заглушка API реестра демонстрационного реестра для ДЕМО-режима.

Отвечает на те же запросы и в том же формате, что и registry.example.invalid, но берёт ответы
из выдуманных файлов demo/registry.parquet и demo/cards.parquet (их создаёт demo/make_demo_data.py).
Так ноутбуки 07 и 09 работают целиком без интернета и без ключа доступа.
"""
import json
from pathlib import Path

import pandas as pd

_DEMO = Path(__file__).resolve().parent.parent / "demo"
_LAT = str.maketrans("ABCEHKMOPTXY", "АВСЕНКМОРТХУ")

_reg = pd.read_parquet(_DEMO / "registry.parquet")
_reg = _reg.astype(object).where(_reg.notna(), None)
_by_day = {day: g for day, g in _reg.groupby("declDate")}
_numbers = _reg["number"].str.upper().str.translate(_LAT)
_cards = pd.read_parquet(_DEMO / "cards.parquet").set_index("id")


def ask(body):
    """Поиск деклараций: по дню регистрации или по части номера, с постраничной выдачей."""
    flt = body.get("filter", {})
    size, page = body.get("size", 100), body.get("page", 0)
    if "regDate" in flt:
        found = _by_day.get(flt["regDate"]["minDate"], _reg.iloc[0:0])
    else:
        text = flt["columnsSearch"][0]["search"].upper().translate(_LAT)
        found = _reg[_numbers.str.contains(text, regex=False)]
    desc = body.get("columnsSort", [{}])[0].get("sort") == "DESC"
    found = found.sort_values("declDate", ascending=not desc)
    return found.iloc[page * size:(page + 1) * size].to_dict("records")


def get_card(decl_id):
    """Карточка одной декларации: заявитель с ФИО руководителя и контактами."""
    if decl_id not in _cards.index:
        return {}
    c = _cards.loc[decl_id]
    return {"applicant": {"surname": c["surname"], "firstName": c["firstName"], "patronymic": c["patronymic"],
                          "contacts": json.loads(c["contacts"])}}
