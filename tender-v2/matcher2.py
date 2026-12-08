# -*- coding: utf-8 -*-
"""
Сопоставление позиций v2 — поиск аналогов ТОЛЬКО среди действующих согласованных КП (tender2.db).

Защита от «похожих по написанию» ошибок (детерминированные запреты, их не может отменить ИИ):
  * действие: монтаж ≠ демонтаж ≠ перемонтаж ≠ ремонт;
  * числа: диаметр, сечение, размеры, толщина, класс бетона/марка, мощность — должны совпадать;
    если наименования отличаются только числами — это разные позиции;
  * термины-«соседи»: ГКЛ/ГВЛ, гидро-/паро-/тепло-/звукоизоляция, ПВХ/ПНД/ППР/сталь…, медь/алюминий,
    внутренний/наружный, приточный/вытяжной, К1/К2, В1/Т3…;
  * единица измерения должна быть совместимой.
Цена: минимальная согласованная за период (по умолчанию 12 мес.), в примечании — последняя и ряд.
"""
import datetime as dt
import json
import os
import re
import sqlite3
import concurrent.futures as cf

from rapidfuzz import fuzz

from etl import norm_key, norm_unit

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "llm_config2.json")

# ------------------------------------------------------------------ нормализация и признаки

STOP = {"и", "в", "на", "с", "по", "для", "из", "под", "до", "от", "при", "или", "к", "у", "о", "об", "за",
        "без", "со", "во", "не", "т", "ч", "мм", "м", "шт", "м2", "м3", "мп", "п", "ед", "тип", "марки", "марка",
        "мм2", "см", "кг", "компл", "комплект", "ру", "толщ", "толщина", "толщиной", "размер", "размером",
        "сечение", "сечением", "диаметр", "диаметром", "длина", "длиной", "высота", "высотой", "ширина",
        "шириной", "гост", "ту", "кв", "куб"}
# латиница, похожая на кириллицу, внутри русских слов («Kабель», «B25»)
HOMO = str.maketrans("aceopxykmhtb", "асеорхукмнтв")
ENDINGS = sorted("""ями ами ого ему ому его ыми ими ией иями ках ках ках ов ев ей ой ий ый ая яя ое ее ые ие ых
                 их ым им ом ем ам ям ах ях ию ью ия ья ие ье ей ую юю а я о е ы и у ю ь""".split(), key=len, reverse=True)


def stem(w):
    if len(w) <= 4 or not re.search(r"[а-я]", w):
        return w
    for e in ENDINGS:
        if w.endswith(e) and len(w) - len(e) >= 4:
            return w[:-len(e)]
    return w


def prep(name):
    """Нормализованная строка для признаков: «Ø20», «ду 20», «d=20» → «d20»; «3х2,5» → «3x2.5»."""
    s = (name or "").lower().replace("ё", "е")
    s = re.sub(r"[a-zа-я]*[а-я][a-zа-я]*", lambda m: m.group(0).translate(HOMO), s)   # смешанные слова → кириллица
    s = re.sub(r"(?<![a-zа-я])([bm])(?=\d)", lambda m: "в" if m.group(1) == "b" else "м", s)   # B25 → в25, M8 → м8
    s = re.sub(r"(\d),(\d)", r"\1.\2", s)
    s = re.sub(r"(?<![0-9.])(мм|см|м)\s?([23])(?![0-9])", lambda m: m.group(1) + ("²" if m.group(2) == "2" else "³"), s)
    s = re.sub(r"(?<=\d)\s*[хx×*]\s*(?=\d)", "x", s)
    s = re.sub(r"(?:ø|⌀)\s*=?\s*(\d)", r" d\1", s)
    s = re.sub(r"(?<![a-zа-я])(?:ф|диам\w*|d|ду|dn|д)\s*=?\s*(\d)", r"d\1", s)
    s = re.sub(r"(?<![a-zа-я])(eis|ei|ip|f|w|r)\s+(\d)", r"\1\2", s)
    s = re.sub(r"\s+", " ", s)
    return s


RX_DIM = re.compile(r"\d+(?:\.\d+)?(?:x\d+(?:\.\d+)?)+")
RX_D = re.compile(r"(?<![a-zа-я])d(\d+(?:\.\d+)?)")
# класс бетона B25/В30 (без пробела: «в 2 слоя» — предлог), марка М150, резьба М8, EI60/EIS 60, IP54, F150, W6, R90
RX_CLASS = re.compile(r"(?<![a-zа-я])(?:([вb])(\d{1,2}(?:\.\d)?)|([мm])(\d{3}|[14-9]|1\d|2\d)|(eis|ei|ip|f|w|r)\s?(\d{1,4}))"
                      r"(?![\d.a-zа-я])")
RX_UNITNUM = re.compile(r"(\d+(?:\.\d+)?)\s*(квт|вт|кв(?!т|\.?м)|ква|кг|т(?![а-я])|мм2|мм|см|л(?![а-я])|а(?![а-я])|м3/ч|м3ч|остан\w*)")
RX_NUM = re.compile(r"\d+(?:\.\d+)?")

ACTIONS = [
    ("demontazh", r"демонт\w*|разбор\w*|разобрат\w*|снятие|снять|извлечен\w*|срубк\w*|вырубк\w*|срезк\w*|демонтир\w*"),
    ("peremontazh", r"перемонт\w*|перенос\w*|перекладк\w*|перевеск\w*"),
    ("remont", r"ремонт\w*|восстановлен\w*|исправлен\w*"),
    ("montazh", r"монтаж\w*|установк\w*|устройств\w*|прокладк\w*|укладк\w*|подключен\w*|сборк\w*|навеск\w*|"
                r"обвязк\w*|монтир\w*|устанавл\w*|облицовк\w*|изготовлен\w*|бетонирован\w*|заливк\w*"),
    ("postavka", r"поставк\w*"),
    ("ispytaniya", r"испытан\w*|пнр|пусконал\w*|наладк\w*|опрессовк\w*|промывк\w*"),
]
ACTION_RX = [(k, re.compile(r"(?<![а-я])(?:" + p + r")")) for k, p in ACTIONS]
# какие действия несовместимы
ACTION_CONFLICT = {frozenset(x) for x in [("demontazh", "montazh"), ("demontazh", "peremontazh"),
                                          ("montazh", "peremontazh"), ("demontazh", "remont"),
                                          ("montazh", "remont"), ("ispytaniya", "montazh"),
                                          ("ispytaniya", "demontazh"), ("postavka", "demontazh")]}

# группы терминов: если в двух наименованиях встречаются РАЗНЫЕ члены одной группы — позиции разные
TERM_GROUPS = {
    "лист": {"гкл": r"гкл(?!в|о)|гипсокартон(?!\w*\s+влагост)", "гклв": r"гклв|влагостойк\w*\s+гипсокарт",
             "гклo": r"гкло|огнестойк\w*\s+гипсокарт", "гвл": r"гвл", "гсп": r"гсп", "цсп": r"цсп",
             "ацл": r"ацл|асбестоцемент", "фанер": r"фанер\w*", "осп": r"осп|osb"},
    "изоляция": {"гидро": r"гидроизол\w*", "паро": r"пароизол\w*", "тепло": r"теплоизол\w*|утеплен\w*|утеплит\w*",
                 "звуко": r"звукоизол\w*|шумоизол\w*", "огне": r"огнезащит\w*"},
    "отделка": {"штукатур": r"штукатур\w*|оштукатур\w*", "шпатл": r"шпа[тк]л\w*|шпаклев\w*",
                "окраска": r"окрас\w*|покрас\w*", "грунт": r"огрунт\w*|грунтован\w*|грунтовк\w*",
                "оклейка": r"оклейк\w*|обо[ия](?![а-я])"},
    "материал_трубы": {"пвх": r"пвх|pvc", "пнд": r"пнд|пэ(?![а-я])|pe(?![a-z])|пэ100|пэ80", "ппр": r"ппр|ppr|pp-r",
                       "пп": r"(?<![а-я])пп(?![а-я])", "сталь": r"стальн\w*|ст(?:\.|аль)(?![а-я])|вгп|электросварн\w*",
                       "нерж": r"нерж\w*", "медь": r"медн\w*(?!\s*жил)", "чугун": r"чугун\w*", "вчшг": r"вчшг",
                       "pex": r"pe-?x|сшит\w*\s+полиэт", "металлопласт": r"металлопласт\w*|металлополим\w*"},
    "проводник": {"медь": r"(?<![а-я])(?:ввг|кввг|nym|пвс|ппгнг|кпсв)|медн\w*\s+жил", "алюм": r"(?<![а-я])(?:аввг|апвбшв|асб|сип)|алюмин\w*\s+жил"},
    "место": {"внутр": r"внутрен\w*|внутриквартир\w*", "наруж": r"наружн\w*|уличн\w*"},
    "вент": {"приток": r"приточ\w*", "вытяж": r"вытяжн\w*", "дым": r"дымоудал\w*|подпор\w*\s+воздух"},
    "вода": {"хол": r"холодн\w*|хвс|(?<![а-я])в1(?![0-9])", "гор": r"горяч\w*|гвс|(?<![а-я])т3(?![0-9])|(?<![а-я])т4(?![0-9])",
             "пож": r"противопожар\w*\s+водопр\w*|(?<![а-я])в2(?![0-9])"},
    "канал": {"быт": r"бытов\w*|хозбыт\w*|(?<![а-я])к1(?![0-9])", "лив": r"ливнев\w*|дождев\w*|(?<![а-я])к2(?![0-9])",
              "дрен": r"дренаж\w*|(?<![а-я])к3(?![0-9])"},
    "покрытие_пола": {"керамогранит": r"керамогранит\w*", "плитка": r"(?<!тротуарн.\s)плитк\w*|кафел\w*",
                      "линолеум": r"линолеум\w*", "ламинат": r"ламинат\w*", "паркет": r"паркет\w*",
                      "наливн": r"наливн\w*|полимерн\w*\s+пол"},
    "слои": {"1сл": r"(?<![а-я0-9])(?:1|один|одн\w*)\s*сло\w*|однослойн\w*", "2сл": r"(?<![а-я0-9])(?:2|два|двух)\s*сло\w*|двухслойн\w*"},
    "материал_учёт": {"с_мат": r"с\s+(?:учетом\s+)?материал\w*|с\s+материал\w*", "без_мат": r"без\s+(?:учета\s+)?материал\w*|без\s+стоимости\s+материал"},
    "дверь_люк": {"дверь": r"двер\w*", "люк": r"(?<![а-я])люк\w*", "ворота": r"ворот(?:а|ами)?(?![а-я])"},
    "форма_воздуховода": {"круг": r"кругл\w*", "прям": r"прямоуг\w*"},
    "прокладка": {"труба": r"в\s+(?:гофро)?труб\w*|в\s+гофр\w*", "лоток": r"(?:в|по)\s+лотк\w*|по\s+лотку",
                  "открыто": r"открыт\w*", "скрыто": r"скрыт\w*|в\s+штроб\w*"},
}
TERM_RX = {g: {k: re.compile(r"(?<![а-яa-z])(?:" + p + ")") for k, p in members.items()}
           for g, members in TERM_GROUPS.items()}

UNIT_FAMILY = {"м": "м", "мп": "м", "м2": "м2", "м3": "м3", "шт": "шт", "компл": "шт", "т": "т", "кг": "кг",
               "точка": "шт", "чел/дн": "чел/дн"}


def features(name, unit=None):
    s = prep(name)
    words = re.findall(r"[a-zа-я0-9]+(?:[.x][0-9]+)*", s)
    # токены с числами (d25, 3x2.5, в25, ei60) — не слова: они разобраны в структурные признаки ниже
    toks = [stem(w) for w in words
            if w not in STOP and len(w) > 1 and not re.match(r"^(?:d|в|м|ei|eis|ip|f|w|r)?\d", w)]
    dims = sorted(tuple(sorted(float(x) for x in m.split("x"))) for m in RX_DIM.findall(s))
    diam = sorted(float(x) for x in RX_D.findall(s))
    classes = sorted({(("в" if g[0] else "м" if g[2] else g[4]), (g[1] or g[3] or g[5]))
                      for g in RX_CLASS.findall(s)})
    unitnums = sorted({(u[:4], float(v)) for v, u in RX_UNITNUM.findall(s)})
    nums = numbers_of(s)
    acts = {k for k, rx in ACTION_RX if rx.search(s)}
    terms = {}
    for g, members in TERM_RX.items():
        hit = {k for k, rx in members.items() if rx.search(s)}
        if hit:
            terms[g] = hit
    return {"s": s, "codes": codes_of(name), "toks": toks, "tokset": set(toks), "dims": dims, "diam": diam,
            "classes": classes,
            "unitnums": unitnums, "nums": nums, "acts": acts, "terms": terms,
            "unit": norm_unit(unit) if unit else None}


def guards(a, b):
    """Запреты «это одна и та же позиция». Возвращает список причин (пусто — запретов нет)."""
    why = []
    for x in a["acts"]:
        for y in b["acts"]:
            if x != y and frozenset((x, y)) in ACTION_CONFLICT:
                why.append(f"действие: {x}≠{y}")
    if a["dims"] and b["dims"] and a["dims"] != b["dims"]:
        why.append("размеры/сечение")
    if a["diam"] and b["diam"] and a["diam"] != b["diam"]:
        why.append("диаметр")
    ca, cb = dict(a["classes"]), dict(b["classes"])
    for k in set(ca) & set(cb):
        if ca[k] != cb[k]:
            why.append(f"класс/марка {k}")
    ua, ub = dict(a["unitnums"]), dict(b["unitnums"])
    for k in set(ua) & set(ub):
        if ua[k] != ub[k]:
            why.append(f"параметр {k}")
    if a.get("codes") and b.get("codes") and not (a["codes"] & b["codes"]):
        why.append(f"марка/модель: {'/'.join(sorted(a['codes']))[:30]}≠{'/'.join(sorted(b['codes']))[:30]}")
    for g in set(a["terms"]) & set(b["terms"]):
        if a["terms"][g] != b["terms"][g] and not (a["terms"][g] & b["terms"][g]):
            why.append(f"термин: {'/'.join(sorted(a['terms'][g]))}≠{'/'.join(sorted(b['terms'][g]))}")
    # одни и те же слова, но разные числа — разные типоразмеры/модели
    if a["nums"] and b["nums"] and a["nums"] != b["nums"] and not why:
        if a["tokset"] == b["tokset"] or fuzz.token_sort_ratio(" ".join(a["toks"]), " ".join(b["toks"])) >= 90:
            why.append("отличаются только числа")
    if a["unit"] and b["unit"] and a["unit"] != b["unit"]:
        fa, fb = UNIT_FAMILY.get(a["unit"], a["unit"]), UNIT_FAMILY.get(b["unit"], b["unit"])
        if fa != fb:
            why.append(f"ед.изм {a['unit']}≠{b['unit']}")
    return why


RX_QUOTED = re.compile(r"[«\"“'']([^»\"”'']{2,40})[»\"”'']")
RX_CODE_TOK = re.compile(r"[A-Za-zА-Яа-яЁё0-9]+(?:[-/.][A-Za-zА-Яа-яЁё0-9]+)*")
RX_NOT_CODE = re.compile(
    r"^(?:\d+(?:[.,]\d+)?(?:[хx×*]\d+(?:[.,]\d+)?)+(?:мм|см|м)?|(?:d|ду|dn|ф|ø)\d.*|[вb]\d{1,2}(?:[.,]\d)?|"
    r"[мm]\d{3}|(?:eis|ei|ip|f|w|r)\d{1,4}|\d+(?:[.,]\d+)?(?:в|вт|квт|ква|кв|а|мм2|мм|см|м2|м3|м|кг|т|л|шт|мп|"
    r"гр|град|сек|мин|ч|мес|лет|г|об|р|руб|%)|\d+(?:[.,]\d+)?|[мm][23]|[a-zа-я]{1,2}\d{0,1})$", re.I)
GENERIC_CODES = {"ls", "frls", "frhf", "ltx", "frlsltx", "lsltx", "hf", "нг", "ral", "din", "гост", "ту", "led", "pvc",
                 "pe", "utp", "ftp", "ip", "ооо", "ао", "сп", "снип", "пвх", "пнд", "ппр", "гкл", "гвл", "гклв", "ацл",
                 "цсп", "осп", "вгп", "пэ", "пп", "ппу", "ндс", "смр", "пнр", "ид", "кмд", "км", "кж", "ар", "ов",
                 "вк", "эом", "сс", "нвк", "моп", "мгн", "одд", "ткп", "ктп", "вру", "щр", "що", "щс"}


GENERIC_CODES |= {"скуд", "апс", "ибп", "сот", "скс", "асу", "соуэ", "асуд", "гвс", "хвс", "итп", "кнс", "лос",
                  "акб", "бп", "мк", "пк", "шк", "шуз", "шув", "удп", "ппкп", "ппку", "ппкоп", "рип", "ивэпр", "ук",
                  "ру", "пп", "ив", "ип", "сп", "фб", "жб", "цпр", "цпс", "ппс", "эппс", "ксб", "хпп", "эпп", "экп",
                  "тпп", "ткп", "мдф", "лдсп", "дсп", "нвф", "ахп", "аов", "аупт", "аппз", "ито", "одк", "вчшг", "вл",
                  "кл", "нн", "вн", "мсб", "шрс", "трс"}


def codes_of(name):
    """Марки, модели, артикулы и названия в кавычках: «КПСЭнг», «КОП-25», «SR100», «Офили»."""
    out = set()
    for m in RX_QUOTED.finditer(name or ""):
        out.add("«" + norm_key(m.group(1)) + "»")
    clean = RX_QUOTED.sub(" ", name or "")
    for tok in RX_CODE_TOK.findall(clean):
        for part in re.split(r"[-/.]", tok):
            low = part.lower().replace("ё", "е")
            short_label = len(low) == 2 and low[0].isdigit() and low[1].isalpha()     # «Тип 1а» / «1в»
            if (len(low) < 3 and not short_label) or low in GENERIC_CODES or (RX_NOT_CODE.match(low) and not short_label):
                continue
            has_d = any(ch.isdigit() for ch in part)
            has_a = any(ch.isalpha() for ch in part)
            upp = sum(1 for ch in part if ch.isupper())
            if (has_d and has_a) or upp >= 2:
                out.add(low.translate(HOMO))
    return out


def numbers_of(s):
    """Числа наименования, кроме цифр внутри артикулов/моделей (их сравнивают как марки)."""
    out = []
    for tok in re.findall(r"[a-zа-я0-9²³][a-zа-я0-9.²³]*", s):
        if not re.search(r"\d", tok):
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?", tok) or RX_NOT_CODE.match(tok.rstrip(".")):
            out += [float(x) for x in RX_NUM.findall(tok)]
    return sorted(out)


def soft_flags(a, b):
    """Не запрет, но и не авто-аналог: размеры/числа есть только у одной позиции («Труба ПНД» vs «Труба ПНД 110»)."""
    out = []
    na = bool(a["nums"] or a["dims"] or a["diam"] or a["classes"])
    nb = bool(b["nums"] or b["dims"] or b["diam"] or b["classes"])
    if na != nb:
        out.append("размеры указаны только у одной позиции")
    if bool(a["acts"]) != bool(b["acts"]):
        out.append("работа vs материал")
    ca, cb = a.get("codes", set()), b.get("codes", set())
    subset_ok = (ca <= cb or cb <= ca) and len(ca & cb) >= 2     # «ПЭ100 SDR17 PN10» vs «ПЭ100 SDR17» — уточнение
    if (ca or cb) and ca != cb and (not ca or not cb or (ca & cb)) and not subset_ok:
        out.append("марка/модель указана только у одной или частично")
    return out


def similarity(a, b):
    """0..100: взаимное покрытие основ слов + порядок. В отличие от token_set_ratio, «подмножество» ≠ 100."""
    if not a["tokset"] or not b["tokset"]:
        return 0
    inter = len(a["tokset"] & b["tokset"])
    cov_a = inter / len(a["tokset"])
    cov_b = inter / len(b["tokset"])
    sort = fuzz.token_sort_ratio(" ".join(a["toks"]), " ".join(b["toks"])) / 100
    return round(100 * (0.4 * min(cov_a, cov_b) + 0.3 * max(cov_a, cov_b) + 0.3 * sort), 1)


# ------------------------------------------------------------------ конфиг ИИ

DEFAULT_CFG = {
    "model": "deepseek-chat", "temperature": 0, "batch_size": 12, "workers": 6, "max_tokens": 6000,
    "timeout_sec": 120, "auto_exact_sim": 96, "cand_sim_min": 45, "n_cands_llm": 8,
    "period_months": 12,
    "system_prompt": (
        "Ты — опытный сметчик тендерного отдела генподрядчика. Для каждой позиции входящего КП выбери среди "
        "кандидатов из базы СОГЛАСОВАННЫХ расценок ту же самую позицию.\n"
        "«Та же позиция» (exact) = взаимозаменяема для расценки: тот же вид работы или материал, то же действие "
        "(монтаж ≠ демонтаж ≠ перемонтаж ≠ ремонт), тот же типоразмер (диаметр, сечение, размеры, толщина), тот же "
        "класс/марка (бетон В25 ≠ В30, EI60 ≠ EI30), тот же материал (ГКЛ ≠ ГВЛ, ПНД ≠ ПВХ ≠ сталь, медь ≠ алюминий), "
        "та же единица измерения. Разные слова для одного и того же (синонимы, порядок слов, сокращения, опечатки, "
        "«покраска»=«окраска», «керамическая плитка»=«кафель») — это exact.\n"
        "close = похожая, но отличается чем-то, что влияет на цену (другой размер, материал, состав работ, общая vs "
        "конкретная формулировка). none = подходящих нет.\n"
        "Кандидаты, помеченные «≠ …», уже признаны отличающимися по правилам — их можно выбрать только как close.\n"
        "same — номера ВСЕХ кандидатов, которые являются той же позицией (для истории цен), включая best.\n"
        "Поле e — первые 3 слова позиции дословно, id не меняй.\n"
        "Ответ — только JSON: {\"r\":[{\"i\":<id>,\"e\":\"...\",\"best\":<номер|-1>,\"same\":[...],"
        "\"verdict\":\"exact|close|none\",\"diff\":\"...\",\"why\":\"до 12 слов\"}]}"),
}


def llm_cfg():
    cfg = dict(DEFAULT_CFG)
    try:
        cfg.update(json.load(open(CONFIG_PATH, encoding="utf-8")))
    except Exception:
        pass
    return cfg


# общие слова-действия: в AND-запрос не идут (встречаются в сотнях тысяч позиций)
GENERIC = {"монтаж", "устройств", "установк", "поставк", "работ", "прокладк", "укладк", "изготовлен", "сборк",
           "подключен", "материал", "комплект", "выполнен", "услуг", "стоимост"}


def fts_terms(f):
    toks = []
    for t in f["toks"]:
        t = re.sub(r"[^a-zа-я0-9]", "", t)
        if len(t) >= 3 and t not in STOP and t not in toks:
            toks.append(t)
    return toks[:8]


def fts_term(t):
    return f'"{t}"*' if len(t) >= 4 else f'"{t}"'


def fts_queries(f):
    """Сначала строгий запрос (все значимые слова, кроме общих действий), затем мягкий (любое слово)."""
    toks = fts_terms(f)
    if not toks:
        return []
    core = [t for t in toks if not any(t.startswith(g) for g in GENERIC)] or toks
    qs = []
    if len(core) >= 2:
        qs.append(" AND ".join(fts_term(t) for t in core[:5]))
        if len(core) >= 3:
            qs.append(" AND ".join(fts_term(t) for t in core[:2]))
    qs.append(" OR ".join(fts_term(t) for t in toks))
    return qs


def iso(d):
    return d.isoformat() if isinstance(d, dt.date) else d


def normalize_scope(scope):
    """Строгая область согласованных КП: {'date_from','date_to','objects'}.

    date_from — 'YYYY-MM-DD'; date_to — ISO (берётся календарный день, время отбрасывается).
    objects — сырые канонические значения files.object/items.object (сравнение точное, без эвристик).
    Пустой/отсутствующий objects — все объекты внутри диапазона дат.
    """
    if not scope:
        return None
    dfrom = str(scope.get("date_from") or "").strip()[:10]
    dto = str(scope.get("date_to") or "").strip()[:10]
    if not dfrom or not dto:
        raise ValueError("scope: нужны date_from и date_to (YYYY-MM-DD)")
    try:
        d1 = dt.date.fromisoformat(dfrom)
        d2 = dt.date.fromisoformat(dto)
    except ValueError as e:
        raise ValueError(f"scope: дата не в формате YYYY-MM-DD: {e}")
    if d1 > d2:
        raise ValueError("scope: date_from больше date_to")
    objs = []
    raw_objs = scope.get("objects") or []
    if isinstance(raw_objs, str):
        raw_objs = [raw_objs]
    for o in raw_objs:
        s = str(o).strip()
        if s and s not in objs:
            objs.append(s)
    return {"date_from": dfrom, "date_to": dto, "objects": objs}


# ------------------------------------------------------------------ сопоставитель

class Matcher2:
    def __init__(self, db_path, scope=None):
        self.con = sqlite3.connect(db_path, check_same_thread=False)
        self.con.row_factory = sqlite3.Row
        self.cfg = llm_cfg()
        self.scope = normalize_scope(scope)
        self._scope_ready = False

    # ---------------------------------------------------------------- строгая область
    def _ensure_scope(self):
        """Один раз на соединение: TEMP-таблицы согласованных файлов области и их (name_key,unit).

        Признак согласованности в серверной БД — files.archived (0/NULL). Отдельного status/verified
        в схеме tender2.db нет. Даты и объекты применяются здесь, ДО top-K FTS и history.
        """
        if not self.scope or self._scope_ready:
            return
        sc = self.scope
        con = self.con
        con.execute("PRAGMA temp_store=FILE")     # 1 ГБ RAM: TEMP на диск, не в память
        con.execute("DROP TABLE IF EXISTS temp._scope_files")
        con.execute("CREATE TEMP TABLE _scope_files(id INTEGER PRIMARY KEY)")
        q = "SELECT id FROM files WHERE IFNULL(archived,0) = 0 AND kp_date >= ? AND kp_date <= ?"
        args = [sc["date_from"], sc["date_to"]]
        if sc["objects"]:
            q += " AND object IN (%s)" % ",".join("?" * len(sc["objects"]))
            args += sc["objects"]
        con.execute("INSERT OR IGNORE INTO temp._scope_files(id) " + q, args)
        con.execute("DROP TABLE IF EXISTS temp._scope_names")
        con.execute("CREATE TEMP TABLE _scope_names(name_key TEXT NOT NULL, unit TEXT NOT NULL DEFAULT '',"
                    " PRIMARY KEY(name_key, unit)) WITHOUT ROWID")
        con.execute("""INSERT OR IGNORE INTO temp._scope_names(name_key, unit)
                       SELECT i.name_key, IFNULL(i.unit,'')
                       FROM items i JOIN temp._scope_files sf ON sf.id = i.file_id
                       WHERE i.name_key IS NOT NULL
                       GROUP BY 1, 2""")
        con.commit()
        self._scope_ready = True

    def _file_eligible(self, file_id):
        if not self.scope:
            return True
        try:
            fid = int(file_id)
        except (TypeError, ValueError):
            return False
        self._ensure_scope()
        return self.con.execute("SELECT 1 FROM temp._scope_files WHERE id = ?", (fid,)).fetchone() is not None

    def scope_info(self):
        return dict(self.scope) if self.scope else None

    # ---------------------------------------------------------------- кандидаты
    def candidates(self, name, unit=None, asof=None, exclude_files=None, only_file=None, k=40):
        """Кандидаты из согласованной базы: точный ключ + FTS + переоценка. asof — только КП строго раньше даты
        (для бэктестов), exclude_files — не брать эти файлы, only_file — искать только в этом КП (эталон).

        Строгий режим (scope в конструкторе): дата и объекты области применяются ДО top-K FTS — имена
        берутся только из согласованных файлов области; архивные и внеобластные КП не участвуют.
        only_file вне области даёт пусто: поиск не переходит на другие файлы."""
        f = features(name, unit)
        key = norm_key(name)
        by_key = {}
        if only_file:
            # эталонный КП: только его позиции; вне области — пусто, без fallback на другие файлы
            if not self._file_eligible(only_file):
                return f, []
            for r in self.con.execute("SELECT * FROM items WHERE file_id = ?", (only_file,)):
                by_key.setdefault((r["name_key"], r["unit"]), dict(r))
        else:
            scoped = bool(self.scope)
            if scoped:
                self._ensure_scope()
                rows = list(self.con.execute(
                    "SELECT n.* FROM names n JOIN temp._scope_names s ON s.name_key = n.name_key"
                    " AND s.unit = IFNULL(n.unit,'') WHERE n.name_key = ?", (key,)))
            else:
                rows = list(self.con.execute("SELECT * FROM names WHERE name_key = ?", (key,)))
            for qi, fq in enumerate(fts_queries(f)):
                if qi == 2 and len(rows) >= 40:     # мягкий OR-запрос — только если строгих мало (он дорогой)
                    break
                lim = 300 if qi == 0 else 200
                try:
                    if scoped:
                        # LIMIT применяется ПОСЛЕ фильтра области, а не до него
                        ids = [r[0] for r in self.con.execute(
                            "SELECT n.id FROM names_fts"
                            " JOIN names n ON n.id = names_fts.rowid"
                            " JOIN temp._scope_names s ON s.name_key = n.name_key AND s.unit = IFNULL(n.unit,'')"
                            " WHERE names_fts MATCH ? ORDER BY bm25(names_fts) LIMIT ?", (fq, lim))]
                    else:
                        ids = [r[0] for r in self.con.execute(
                            "SELECT rowid FROM names_fts WHERE names_fts MATCH ? ORDER BY bm25(names_fts) LIMIT ?",
                            (fq, lim))]
                    if ids:
                        rows += list(self.con.execute(
                            f"SELECT * FROM names WHERE id IN ({','.join('?' * len(ids))})", ids))
                except sqlite3.OperationalError:
                    pass
            for r in rows:
                by_key.setdefault((r["name_key"], r["unit"]), dict(r))
            if asof or exclude_files:
                # бэктест: наименование годится, только если есть строка раньше даты и не из исключённых КП
                ex = list(exclude_files or ())
                q = "SELECT 1 FROM items i WHERE i.name_key = ? AND IFNULL(i.unit,'') = ?"
                extra = []
                if asof:
                    q += " AND i.kp_date < ?"
                    extra.append(iso(asof))
                if ex:
                    q += f" AND i.file_id NOT IN ({','.join('?' * len(ex))})"
                    extra += ex
                if scoped:
                    q += " AND i.file_id IN (SELECT id FROM temp._scope_files)"
                q += " LIMIT 1"
                by_key = {kk: r for kk, r in by_key.items()
                          if self.con.execute(q, [kk[0], kk[1] or ""] + extra).fetchone()}
        out = []
        for kk, r in by_key.items():
            g = features(r["name"], r["unit"])
            sim = 100.0 if r["name_key"] == key else similarity(f, g)
            if sim < self.cfg["cand_sim_min"]:
                continue
            why = [] if r["name_key"] == key and (not unit or not r["unit"] or norm_unit(unit) == r["unit"]) \
                else guards(f, g)
            soft = soft_flags(f, g) if r["name_key"] != key else []
            if soft and sim >= self.cfg["auto_exact_sim"]:
                sim = self.cfg["auto_exact_sim"] - 0.5     # «общее vs конкретное» — без авто-аналога, решает ИИ
            out.append({"name": r["name"], "name_key": r["name_key"], "unit": r["unit"], "sim": sim,
                        "veto": why, "soft": soft, "razdel": r["razdel"], "vid": r["vid"]})
        out.sort(key=lambda c: (bool(c["veto"]), -c["sim"]))
        return f, out[:k]

    # ---------------------------------------------------------------- цены
    def history(self, keys_units, asof=None, exclude_files=None, only_file=None):
        """Все согласованные строки для набора (name_key, unit).

        Строгий режим: всегда только файлы области (дата/объекты/не архив) — в том числе для вызовов
        без аргументов из component fallback в process2 (цена работы/материалов). only_file вне
        области даёт пусто и не подменяется другими файлами."""
        if not keys_units:
            return []
        if only_file and not self._file_eligible(only_file):
            return []
        if self.scope:
            self._ensure_scope()
        q = " OR ".join("(i.name_key = ? AND IFNULL(i.unit,'') = ?)" for _ in keys_units)
        args = [x for k, u in keys_units for x in (k, u or "")]
        cond = ""
        if self.scope:
            cond += " AND IFNULL(f.archived,0) = 0 AND i.file_id IN (SELECT id FROM temp._scope_files)"
        if asof:
            cond += " AND i.kp_date < ?"
            args.append(iso(asof))
        if only_file:
            cond += " AND i.file_id = ?"
            args.append(only_file)
        rows = [dict(r) for r in self.con.execute(
            f"""SELECT i.*, f.fname, f.path FROM items i JOIN files f ON f.id = i.file_id
                WHERE ({q}){cond}""", args)]
        ex = set(exclude_files or ())
        return [r for r in rows if r["file_id"] not in ex]

    def aggregate(self, rows, today=None, period_months=None):
        """Минимальная согласованная за период; последняя; ряд из 3; признак «старая расценка».

        Строгий режим: период — это диапазон области; скользящее «сегодня» не применяется, статус old
        (цена вне периода) не выставляется: все строки уже внутри области."""
        if not rows:
            return None
        strict = bool(self.scope)
        if strict:
            since = self.scope["date_from"]
            pm = period_months if period_months is not None else self.cfg["period_months"]
            today = today or dt.date.fromisoformat(self.scope["date_to"])
        else:
            today = today or dt.date.today()
            pm = period_months or self.cfg["period_months"]
            since = (today - dt.timedelta(days=int(pm * 30.44))).isoformat()
        rows = sorted(rows, key=lambda r: (r["kp_date"] or "", r["id"]))
        last = rows[-1]
        inper = [r for r in rows if (r["kp_date"] or "") >= since]
        series, seen = [], set()
        for r in reversed(rows):
            sig = (r["kp_date"], r["price"], r["object"])
            if sig in seen:
                continue
            seen.add(sig)
            series.append(r)
            if len(series) == 3:
                break
        if inper:
            ref = min(inper, key=lambda r: (r["price"], [-ord(c) for c in (r["kp_date"] or "")]))
            status = "ok"
        else:
            ref = last
            status = "ok" if strict else "old"
        return {"status": status, "ref": ref, "last": last, "series": series, "since": since,
                "n_rows": len(rows), "n_period": len(inper), "n_objects": len({r["object"] for r in rows}),
                "period_months": pm}

    # ---------------------------------------------------------------- ИИ-арбитр
    def _llm_batch(self, batch, cfg):
        import llm2
        lines = []
        for i, (name, unit, cands) in enumerate(batch):
            cl = []
            for j, c in enumerate(cands):
                flag = f"  ≠ {', '.join(c['veto'])}" if c["veto"] else (
                    f"  ~ {', '.join(c['soft'])}" if c.get("soft") else "")
                cl.append(f"   {j}: {c['name'][:200]} [{c['unit'] or ''}]{flag}")
            lines.append(f"id {i}: {name[:220]} [{unit or ''}]\n" + "\n".join(cl))
        msg = [{"role": "system", "content": cfg["system_prompt"]},
               {"role": "user", "content": "\n\n".join(lines)}]
        res, raw = llm2.chat(msg, model=cfg["model"], json_mode=True, temperature=cfg["temperature"],
                             max_tokens=cfg["max_tokens"], timeout=cfg["timeout_sec"])
        out = {}
        if not res or not isinstance(res.get("r"), list):
            return None
        for r in res["r"]:
            try:
                i = int(r["i"])
                name = batch[i][0]
            except Exception:
                continue
            e = str(r.get("e", "")).lower()
            if fuzz.partial_ratio(" ".join(e.split()[:3]), " ".join(name.lower().split()[:6])) < 60:
                continue
            out[i] = r
        return out

    def llm_arbiter(self, tasks):
        """tasks: [(name, unit, cands)] → [dict|None]"""
        cfg = self.cfg
        bs = cfg["batch_size"]
        batches = [list(range(s, min(s + bs, len(tasks)))) for s in range(0, len(tasks), bs)]
        results = [None] * len(tasks)

        def run(idx):
            sub = [(tasks[i][0], tasks[i][1], tasks[i][2][:cfg["n_cands_llm"]]) for i in idx]
            out = self._llm_batch(sub, cfg)
            if out is None or len(out) < len(sub) * 0.8:     # сдвиг/сбой — переспрашиваем половинками
                if len(sub) > 3:
                    h = len(idx) // 2
                    return run(idx[:h]) + run(idx[h:])
                out = out or {}
            return [(i, out.get(j)) for j, i in enumerate(idx)]
        with cf.ThreadPoolExecutor(max_workers=cfg["workers"]) as ex:
            for part in ex.map(run, batches):
                for i, r in part:
                    results[i] = r
        return results

    # ---------------------------------------------------------------- основной метод
    def match_many(self, items, use_llm=True, asof=None, exclude_files=None, ref_file=None, today=None,
                   period_months=None, progress=None, prefer_object=None):
        """items: [{"name","unit"}] → [result]. result: status exact|close|none, agg, cands, chosen, why, src.
        prefer_object — объект КП: цена берётся из согласованных КП этого объекта, а если по нему аналога нет —
        по всем объектам (agg["scope"] = "object" / "all", agg["other"] — справочно минимум по всем объектам).
        Строгий режим (scope): prefer_object игнорируется, ref_file учитывается только если он в области."""
        if self.scope:
            prefer_object = None
        results = []
        pending = []
        for n, it in enumerate(items):
            res = {"status": "none", "agg": None, "cands": [], "chosen": None, "why": "", "src": "base"}
            # 1) эталонный КП (сверка корректировки / следующего этапа)
            if ref_file and self._file_eligible(ref_file):
                f, rc = self.candidates(it["name"], it.get("unit"), only_file=ref_file, k=8)
                top = rc[0] if rc else None
                if top and not top["veto"] and top["sim"] >= self.cfg["auto_exact_sim"]:
                    rows = self.history([(top["name_key"], top["unit"])], only_file=ref_file)
                    agg = self.aggregate(rows, today, period_months=1200)
                    if agg:
                        agg["ref"] = max(rows, key=lambda r: r["kp_date"] or "")
                        agg["status"] = "ok"
                    res.update(status="exact", agg=agg, chosen=top, src="ref", why="позиция эталонного КП")
                    results.append(res)
                    continue
            if self.scope and ref_file:
                res['why'] = 'В выбранном КП-эталоне однозначный аналог не найден.'
                results.append(res)
                continue
            f, cands = self.candidates(it["name"], it.get("unit"), asof=asof, exclude_files=exclude_files)
            res["cands"] = cands
            top = cands[0] if cands else None
            if top and not top["veto"] and top["sim"] >= self.cfg["auto_exact_sim"]:
                res.update(status="exact", chosen=top, why="совпадение наименования")
                res["same"] = [c for c in cands if not c["veto"] and c["sim"] >= self.cfg["auto_exact_sim"]]
            elif cands and use_llm:
                pending.append(n)
            elif top:
                res.update(status="close", chosen=top, why="без ИИ: ближайшая")
            results.append(res)
            if progress and n % 20 == 0:
                progress(5 + 30 * n / max(1, len(items)))
        if pending:
            verdicts = self.llm_arbiter([(items[n]["name"], items[n].get("unit"), results[n]["cands"])
                                         for n in pending])
            for n, v in zip(pending, verdicts):
                res = results[n]
                cands = res["cands"][:self.cfg["n_cands_llm"]]
                if not v:
                    res.update(status="close", chosen=cands[0], why="ИИ не ответил: ближайшая")
                    continue
                best = v.get("best", -1)
                try:
                    best = int(best)
                except Exception:
                    best = -1
                verdict = str(v.get("verdict", "none")).lower()
                if not (0 <= best < len(cands)) or verdict == "none":
                    res.update(status="none", chosen=None, why=str(v.get("why", ""))[:120])
                    continue
                ch = cands[best]
                if verdict == "exact" and ch["veto"]:
                    verdict = "close"         # правило сильнее ИИ
                if verdict == "exact" and ch.get("soft"):
                    verdict = "close"         # «общее vs конкретное», марка только у одной — без авто-цены
                diff = str(v.get("diff") or "").strip(" .-—").lower()
                if verdict == "exact" and diff and diff not in ("нет", "отличий нет", "без отличий", "none", "-"):
                    verdict = "close"         # ИИ сам назвал отличие — это не «та же позиция»
                res.update(status="exact" if verdict == "exact" else "close", chosen=ch,
                           why=str(v.get("why", ""))[:120])
                same = []
                for j in (v.get("same") or []):
                    try:
                        j = int(j)
                    except Exception:
                        continue
                    if 0 <= j < len(cands) and not cands[j]["veto"]:
                        same.append(cands[j])
                res["same"] = same or [ch]
        # цены
        for n, res in enumerate(results):
            if res["src"] == "ref" or not res["chosen"]:
                continue
            group = res.get("same") if res["status"] == "exact" else [res["chosen"]]
            keys = list({(c["name_key"], c["unit"]) for c in (group or [res["chosen"]])})
            rows = self.history(keys, asof=asof, exclude_files=exclude_files)
            res["agg"] = self.aggregate_for_object(rows, prefer_object, today, period_months)
        return results

    def aggregate_for_object(self, rows, prefer_object, today=None, period_months=None):
        """Приоритет объекта КП: свои согласованные цены, иначе — все объекты.

        Строгий режим: объекты заданы областью, object_pref игнорируется (никакого «по всем объектам»)."""
        if self.scope:
            return self.aggregate(rows, today, period_months)
        if not prefer_object:
            return self.aggregate(rows, today, period_months)
        own = [r for r in rows if r.get("object") == prefer_object]
        agg_all = self.aggregate(rows, today, period_months)
        if not own:
            if agg_all:
                agg_all["scope"] = "all"
                agg_all["object"] = prefer_object
            return agg_all
        agg = self.aggregate(own, today, period_months)
        agg["scope"] = "object"
        agg["object"] = prefer_object
        # справочно: по всем объектам дешевле или свежее, чем по своему
        if agg_all and agg_all["status"] == "ok" and (agg["status"] == "old" or
                                                       agg_all["ref"]["price"] < agg["ref"]["price"] - 0.009):
            agg["other"] = agg_all["ref"]
        return agg

    # ---------------------------------------------------------------- эталонные КП
    def suggest_refs(self, items, k=3, min_share=0.3, prefer_object=None):
        """Похожие согласованные КП (корректировка / следующий этап): доля позиций входящего КП,
        чьи наименования дословно есть в КП базы. КП выбранного объекта — первыми."""
        keys = list({norm_key(it["name"]) for it in items if it.get("name")})
        if not keys:
            return []
        if self.scope:
            self._ensure_scope()
            prefer_object = None      # строгий режим: приоритет объекта не применяется
        cnt = {}
        for s in range(0, len(keys), 500):
            part = keys[s:s + 500]
            q = ",".join("?" * len(part))
            sql = f"SELECT file_id, COUNT(DISTINCT name_key) FROM items WHERE name_key IN ({q})"
            if self.scope:
                sql += " AND file_id IN (SELECT id FROM temp._scope_files)"
            sql += " GROUP BY file_id"
            for fid, n in self.con.execute(sql, part):
                cnt[fid] = cnt.get(fid, 0) + n
        top = sorted(cnt.items(), key=lambda x: -x[1])[:k * 6]
        if prefer_object:
            objs = dict(self.con.execute(
                f"SELECT id, object FROM files WHERE id IN ({','.join('?' * len(top))})", [f for f, _ in top]).fetchall())                 if top else {}
            top.sort(key=lambda x: (objs.get(x[0]) != prefer_object, -x[1]))
        out = []
        for fid, n in top:
            share = n / len(keys)
            if share < min_share:
                continue
            r = self.con.execute("SELECT id, fname, object, razdel, kp_date, supplier, n_items FROM files WHERE id=?",
                                 (fid,)).fetchone()
            if r:
                out.append(dict(r) | {"matched": n, "share": round(share, 2)})
            if len(out) == k:
                break
        return out


# ------------------------------------------------------------------ разбор поискового запроса (чат)

SEARCH_SYSTEM = """Ты разбираешь запросы тендерного специалиста к каталогу СОГЛАСОВАННЫХ расценок.
Вход — последние реплики пользователя (последняя — текущая; предыдущие — контекст уточнений).
Верни JSON: {{"query": "что искать — наименование работы/материала без фильтров",
"object": "объект или null", "razdel": "раздел из списка или null", "vid": "вид работ из списка раздела или null",
"year": число или null, "date_from": "ГГГГ-ММ-ДД или null", "price_min": число или null, "price_max": число или null,
"explain": "как понял запрос, до 12 слов"}}
Уточнения («а на Парусной?», «только 2025», «дешевле 1000») применяй к предыдущему запросу.
Объекты: {objects}.
Разделы и виды работ:
{taxonomy}"""


def _search_system(con):
    try:
        vidy = json.loads(con.execute("SELECT v FROM meta WHERE k='vidy'").fetchone()[0])
        tax = "\n".join(f"- {r['name']}: " + "; ".join(v["name"] for v in r["vidy"]) for r in vidy["razdely"])
    except Exception:
        tax = ""
    from etl import map_object as _mo
    objs = sorted({_mo(o) or o for (o,) in con.execute("SELECT DISTINCT object FROM files") if o})
    return SEARCH_SYSTEM.format(objects=", ".join(objs), taxonomy=tax)


def _search_intent(self, messages):
    import llm2
    fallback = {"query": messages[-1], "object": None, "razdel": None, "vid": None, "year": None,
                "date_from": None, "price_min": None, "price_max": None, "explain": None}
    if not llm2.KEY:
        return fallback
    msg = [{"role": "system", "content": _search_system(self.con)},
           {"role": "user", "content": json.dumps(messages[-6:], ensure_ascii=False)}]
    res, _raw = llm2.chat(msg, model="deepseek-chat", json_mode=True, temperature=0, max_tokens=400, timeout=40,
                          retries=1)
    if not res:
        return fallback
    out = {**fallback, **{k: res.get(k) for k in fallback if res.get(k) not in ("", "null")}}
    # раздел/вид — только из справочника
    try:
        vidy = json.loads(self.con.execute("SELECT v FROM meta WHERE k='vidy'").fetchone()[0])
        tax = {r["name"]: [v["name"] for v in r["vidy"]] for r in vidy["razdely"]}
        if out["razdel"] not in tax:
            out["razdel"] = None
        if out["vid"] and (not out["razdel"] or out["vid"] not in tax[out["razdel"]]):
            out["vid"] = None
    except Exception:
        out["razdel"] = out["vid"] = None
    return out


Matcher2.search_intent = _search_intent
