"""
preprocess.py — разбор выгрузок ЦИАН (Instant Data Scraper) из data/*.xlsx.

Результат:
    features/raw_features.csv    — все распознанные объявления
    features/train_features.csv  — отфильтрованные объявления для обучения
                                   (торговые/ПСН помещения на 1-м этаже, с точной ценой)

Запуск:
    python preprocess.py
"""

import glob
import os
import re
import sys

import pandas as pd

DATA_DIR = "data"
OUT_DIR = "features"

# Типы помещений, которые оставляем для обучения
TARGET_TYPES = {"Торговая площадь", "Свободного назначения"}
METRO_RE = re.compile(r"(\d+)\s*минут\w*\s+(пешком|на транспорте)")
SELLER_TYPES = ["Агентство недвижимости", "Риелтор", "Ук・оф.Представитель", "Застройщик", "Собственник"]

# Районы Москвы -> административный округ (125 районов + Новая Москва)
OKRUG_DISTRICTS = {
    "ЦАО": "Арбат, Басманный, Замоскворечье, Красносельский, Мещанский, Пресненский, Таганский, "
           "Тверской, Хамовники, Якиманка",
    "САО": "Аэропорт, Беговой, Бескудниковский, Войковский, Восточное Дегунино, Головинский, Дмитровский, "
           "Западное Дегунино, Коптево, Левобережный, Молжаниновский, Савеловский, Сокол, Тимирязевский, "
           "Ховрино, Хорошевский",
    "СВАО": "Алексеевский, Алтуфьевский, Бабушкинский, Бибирево, Бутырский, Лианозово, Лосиноостровский, "
            "Марфино, Марьина Роща, Останкинский, Отрадное, Ростокино, Свиблово, Северное Медведково, "
            "Северный, Южное Медведково, Ярославский",
    "ВАО": "Богородское, Вешняки, Восточное Измайлово, Восточный, Гольяново, Ивановское, Измайлово, "
           "Косино-Ухтомский, Метрогородок, Новогиреево, Новокосино, Перово, Преображенское, "
           "Северное Измайлово, Соколиная Гора, Сокольники",
    "ЮВАО": "Выхино-Жулебино, Капотня, Кузьминки, Лефортово, Люблино, Марьино, Некрасовка, Нижегородский, "
            "Печатники, Рязанский, Текстильщики, Южнопортовый",
    "ЮАО": "Бирюлево Восточное, Бирюлево Западное, Братеево, Даниловский, Донской, Зябликово, "
           "Москворечье-Сабурово, Нагатино-Садовники, Нагатинский Затон, Нагорный, "
           "Орехово-Борисово Северное, Орехово-Борисово Южное, Царицыно, Чертаново Северное, "
           "Чертаново Центральное, Чертаново Южное",
    "ЮЗАО": "Академический, Гагаринский, Зюзино, Коньково, Котловка, Ломоносовский, Обручевский, "
            "Северное Бутово, Теплый Стан, Черемушки, Южное Бутово, Ясенево",
    "ЗАО": "Внуково, Дорогомилово, Крылатское, Кунцево, Можайский, Ново-Переделкино, Очаково-Матвеевское, "
           "Проспект Вернадского, Раменки, Солнцево, Тропарево-Никулино, Филевский парк, Фили-Давыдково",
    "СЗАО": "Куркино, Митино, Покровское-Стрешнево, Северное Тушино, Строгино, Хорошево-Мневники, "
            "Щукино, Южное Тушино",
    "ЗелАО": "Крюково, Матушкино, Савелки, Силино, Старое Крюково",
}
DISTRICT_TO_OKRUG = {
    d.strip().lower(): okrug for okrug, names in OKRUG_DISTRICTS.items() for d in names.split(",")
}
OKRUGS = set(OKRUG_DISTRICTS) | {"НАО", "ТАО"}

# Помещение продаётся вместе с действующим арендатором (по тексту описания)
TENANT_RE = re.compile(r"арендн\w* бизнес|\bГАБ\b|\bПАБ\b|окупаемост|с арендатор", re.IGNORECASE)
# Населённые пункты Новой Москвы/Зеленограда, которые ЦИАН ставит перед улицей
SETTLEMENT_RE = re.compile(r"поселение|^пос\.|^п\.|^д\.|^Зеленоград$|^Московский$|^Троицк$")


def get_okrug(district: str | None, texts: list[str]) -> str | None:
    """Округ: из ячейки «САО», «НАО (Новомосковский)» и т.п., иначе — по району."""
    for c in texts:
        if c in OKRUGS:
            return c
        if c.startswith("НАО"):
            return "НАО"
        if c.startswith("ТАО"):
            return "ТАО"
    if district:
        return DISTRICT_TO_OKRUG.get(district.replace("ё", "е").lower())
    return None


# ----------------------------- Вспомогательные функции -----------------------------
def to_number(text: str) -> float | None:
    """'1 650 000 000 ₽' -> 1650000000.0, '26,5' -> 26.5"""
    if text is None:
        return None
    s = re.sub(r"[\s\u00a0\u202f₽]", "", str(text)).replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def is_url(text: str) -> bool:
    return text.startswith(("http", "data:"))


def parse_type_line(line: str) -> dict:
    """'Торговая площадь・351 м²・1/11 этаж・Класс A' -> словарь признаков."""
    res = {"object_type": None, "subtype": None, "area": None, "is_lot": False,
           "floor": None, "floors_count": None, "building_class": None}
    parts = [p.strip() for p in line.split("・")]
    res["object_type"] = parts[0]
    for p in parts[1:]:
        if "м²" in p:
            if "–" in p or "-" in p.replace("м²", ""):
                res["is_lot"] = True  # диапазон площадей => несколько лотов
            res["area"] = to_number(p.split("–")[0])
        elif "этаж" in p:
            m = re.search(r"(-?\d+)\s*/\s*(\d+)", p)
            if m:
                res["floor"], res["floors_count"] = int(m.group(1)), int(m.group(2))
            else:
                m = re.search(r"(-?\d+)\s*этаж", p)
                if m:
                    res["floor"] = int(m.group(1))
        elif p.startswith("Класс"):
            res["building_class"] = p.replace("Класс", "").strip()
        elif res["subtype"] is None:
            res["subtype"] = p  # например «Супермаркет», «Стрит ритейл»
    return res


def parse_row(cells: list[str]) -> dict | None:
    """Разбирает одну строку выгрузки. Колонки у ЦИАН «плавают», поэтому ищем по содержимому."""
    url = next((c for c in cells if "/sale/commercial/" in c), None)
    if url is None:
        return None
    m = re.search(r"/sale/commercial/(\d+)", url)
    row = {"id": m.group(1), "url": url.split("?")[0]}

    texts = [c for c in cells if not is_url(c)]

    type_line = next((c for c in texts if "・" in c and "м²" in c and "₽" not in c), None)
    if type_line is None:
        return None
    row.update(parse_type_line(type_line))

    price_cell = next((c for c in texts if re.fullmatch(r"(от\s+)?[\d\s\u00a0\u202f]+₽", c)), None)
    if price_cell:
        row["is_lot"] = row["is_lot"] or price_cell.startswith("от")
        row["price"] = to_number(price_cell)
    else:
        row["price"] = None

    m2_cell = next((c for c in texts if "₽/м²" in c), "")
    row["price_m2"] = to_number(m2_cell.split("₽")[0]) if m2_cell else None
    if "включая НДС" in m2_cell:
        row["vat"] = "included"
    elif "НДС не облагается" in m2_cell:
        row["vat"] = "not_taxed"
    else:
        row["vat"] = "unknown"

    # Если общая цена не попала в выгрузку — восстанавливаем из цены за м²
    row["price_estimated"] = False
    if row["price"] is None and row["price_m2"] and row["area"] and not row["is_lot"]:
        row["price"] = round(row["price_m2"] * row["area"])
        row["price_estimated"] = True

    long_texts = [c for c in texts if len(c) > 100]
    row["description"] = max(long_texts, key=len) if long_texts else ""
    row["is_rental_business"] = row["object_type"] == "Арендный бизнес" or any(
        c.startswith("Прибыль") for c in texts)
    row["has_tenant"] = row["is_rental_business"] or bool(TENANT_RE.search(row["description"]))

    row["district"] = next((c.replace("р-н", "").strip() for c in texts if c.startswith("р-н ")), None)
    row["okrug"] = get_okrug(row["district"], texts)

    metro_idx = next((i for i, c in enumerate(texts) if c.startswith("м. ")), None)
    row["metro"] = texts[metro_idx][3:].strip() if metro_idx is not None else None
    row["street"], row["house"], row["settlement"] = None, None, None
    if metro_idx is not None:
        rest = texts[metro_idx + 1:]
        if rest and SETTLEMENT_RE.search(rest[0]):
            row["settlement"] = rest[0]
            rest = rest[1:]
        if rest:
            row["street"] = rest[0]
        if len(rest) > 1 and len(rest[1]) <= 12 and re.search(r"\d", rest[1]) and "₽" not in rest[1]:
            row["house"] = rest[1]

    remote = next((m for m in (METRO_RE.fullmatch(c) for c in texts) if m), None)
    row["metro_minutes"] = int(remote.group(1)) if remote else None
    row["metro_on_foot"] = bool(remote and remote.group(2) == "пешком")

    row["seller_type"] = next((s for s in SELLER_TYPES if s in texts), "Не указан")
    row["is_owner"] = "Собственник" in texts
    return row


def process_file(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, dtype=str).fillna("")
    rows = []
    for _, r in df.iterrows():
        cells = [str(v).strip() for v in r.values if str(v).strip()]
        parsed = parse_row(cells)
        if parsed:
            parsed["source_file"] = os.path.basename(path)
            rows.append(parsed)
    return pd.DataFrame(rows)


def build_train_features(raw: pd.DataFrame) -> pd.DataFrame:
    """Отбор объявлений по границам проекта (см. design_doc.md)."""
    df = raw[
        raw["object_type"].isin(TARGET_TYPES)
        & (raw["floor"] == 1)
        & ~raw["is_lot"]
        & ~raw["is_rental_business"]
        & raw["price"].notna()
        & raw["area"].notna()
    ].copy()
    # Дубли одного объекта от разных агентов: одинаковый адрес + площадь
    df = df.drop_duplicates(subset=["street", "house", "area"], keep="first")
    df["price_m2"] = df["price"] / df["area"]
    cols = ["id", "object_type", "area", "floors_count", "okrug", "district", "metro",
            "metro_minutes", "metro_on_foot", "vat", "seller_type", "is_owner", "has_tenant",
            "street", "house", "price_m2", "price"]
    return df[cols].reset_index(drop=True)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    files = sorted(glob.glob(os.path.join(DATA_DIR, "*.xls*")))
    if not files:
        print(f"В папке '{DATA_DIR}' нет Excel-файлов.")
        return

    frames = []
    for f in files:
        part = process_file(f)
        print(f"{f}: распознано {len(part)} объявлений")
        frames.append(part)

    raw = pd.concat(frames, ignore_index=True).drop_duplicates(subset=["id"])
    os.makedirs(OUT_DIR, exist_ok=True)
    raw.to_csv(os.path.join(OUT_DIR, "raw_features.csv"), index=False, encoding="utf-8-sig")

    train = build_train_features(raw)
    train.to_csv(os.path.join(OUT_DIR, "train_features.csv"), index=False, encoding="utf-8-sig")

    print(f"\nВсего уникальных объявлений: {len(raw)}")
    print("По типам:", raw["object_type"].value_counts().to_dict())
    print("Этажи:", raw["floor"].value_counts(dropna=False).to_dict())
    print("Округа (для обучения):", train["okrug"].value_counts(dropna=False).to_dict())
    print(f"Для обучения (торговые/ПСН, 1 этаж, точная цена): {len(train)}")


if __name__ == "__main__":
    main()