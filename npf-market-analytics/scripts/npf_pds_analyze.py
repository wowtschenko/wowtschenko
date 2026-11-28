# -*- coding: utf-8 -*-
"""
Анализ файла «Оценка привлечения средств по ПДС» (статистика НАПФ по рынку НПФ).

Использование:
  python npf_pds_analyze.py <путь к xlsx> <путь к выходному .md>

Основные значения в xlsx нарастающим итогом с 01.01.2024; графа 7 — по договорам
с начала текущего года. Дата данных берётся из первичного заголовка таблицы.
Метрики:
  клиенты          = кол.3 - кол.4   (заключённые - прекращённые договоры ПДС)
  новые взносы     = кол.6 + кол.7   (сберегательные взносы граждан)
  привлечённые AUM = кол.5 - кол.22  (поступившие всего - все выплаты)
Периоды получаются разницей листов:
  накоплено с 01.01.2024 = лист текущей даты
  текущий год = текущий лист - лист 31.12 предыдущего года
  месяц = текущий лист - лист предыдущего месяца
"""
import sys
import re
from datetime import datetime
import pandas as pd


def load(path):
    x = pd.ExcelFile(path)
    # первый лист в файле — самая свежая дата, последний — самая старая
    return {s: x.parse(s, header=None) for s in x.sheet_names}


def primary_data_date(df):
    """Дата данных из первичного заголовка таблицы, например C2.
    Имя файла и техническое имя вкладки датой не заменяют."""
    for i in range(min(6, df.shape[0])):
        for j in range(min(8, df.shape[1])):
            value = df.iloc[i, j]
            if not isinstance(value, str):
                continue
            match = re.search(r"по\s+состоянию\s+на\s+(\d{2}\.\d{2}\.\d{4})",
                              value, flags=re.IGNORECASE)
            if match:
                return match.group(1)
    return None


def date_key(value):
    """Нормализация DD.MM.YY / DD.MM.YYYY для сравнения даты и имени листа."""
    for fmt in ("%d.%m.%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(value, fmt).date().isoformat()
        except (TypeError, ValueError):
            pass
    return None


def fund_rows(df):
    """Строки фондов: текстовое имя с буквами и числовые данные в следующей графе.
    Числовые заголовки, пустые значения и «Итого» исключаются."""
    out = {}
    for i in range(df.shape[0]):
        name = df.iloc[i, 2]
        if not isinstance(name, str):
            continue
        name = name.strip()
        if not name or not any(ch.isalpha() for ch in name):
            continue
        c3 = df.iloc[i, 3]
        if not isinstance(c3, (int, float)) or pd.isna(c3):
            continue
        if name.lower().startswith("итого"):
            continue
        out[name] = i
    return out


def val(df, i, col):
    v = df.iloc[i, col]
    if pd.isna(v):
        return 0.0
    if isinstance(v, str):
        v = v.strip().replace(" ", "").replace(",", ".")
        if v in ("-", ""):
            return 0.0
        return float(v)
    return float(v)


# Алиасы переименованных фондов: ключ canon() нового имени -> ключ старого.
# При переименовании накопленная база старого имени входит в базу нового —
# перенос портфеля не считается притоком (правило АЛГОРИТМА § 8, 14.11.2026).
ALIAS_CANON = {"ИНГОССТРАХ": "СОЦИУМ"}


def canon(name):
    """Ключ для сопоставления фонда между листами: имена фондов в листах НАПФ
    различаются месяц к месяцу (АО "ВТБ" -> АО НПФ ВТБ и т.п.)."""
    s = str(name).upper().replace("«", "").replace("»", "").replace('"', " ")
    for token in ("АО", "НПФ", "ФОНД", "ФОНДА"):
        s = s.replace(token, " ")
    s = "".join(s.split())
    return ALIAS_CANON.get(s, s)


def market_line(df):
    """Строка «Итого» (col1='Итого'); возвращает метрики рынка нарастающим итогом."""
    for i in range(df.shape[0]):
        label = str(df.iloc[i, 1]).strip() if pd.notna(df.iloc[i, 1]) else ""
        if label.lower().startswith("итого"):
            return dict(
                clients=val(df, i, 3) - val(df, i, 4),
                contribs=val(df, i, 6) + val(df, i, 7),
                aum=val(df, i, 5) - val(df, i, 22),
                repeat=val(df, i, 6), first=val(df, i, 7),
                inflow=val(df, i, 5),
                payouts=val(df, i, 22), buyout=val(df, i, 23) + val(df, i, 24),
            )
    return None


def metrics(df):
    """Для каждого фонда: метрики нарастающим итогом с 01.01.2024.
    Ключ — каноническое имя (canon), т.к. написание фонда меняется между листами."""
    m = {}
    for name, i in fund_rows(df).items():
        m[canon(name)] = dict(
            name=name,
            clients=val(df, i, 3) - val(df, i, 4),
            contribs=val(df, i, 6) + val(df, i, 7),
            aum=val(df, i, 5) - val(df, i, 22),
            repeat=val(df, i, 6), first=val(df, i, 7),
            employer=val(df, i, 8), cofin=val(df, i, 9), lump=val(df, i, 10),
            rops=val(df, i, 11), inflow=val(df, i, 5),
            contracts_new=val(df, i, 3), contracts_end=val(df, i, 4),
            payouts=val(df, i, 22), buyout=val(df, i, 23) + val(df, i, 24),
        )
    return m


def diff(m_cur, m_base):
    """Разница метрик между двумя листами.
    Фонд, которого нет в базовом листе, получает нулевую базу (новичок)."""
    out = {}
    for key, cur in m_cur.items():
        base = m_base.get(key, {})  # фонда нет в базовом листе -> база 0
        out[key] = {k: cur[k] for k in cur if not isinstance(cur[k], (int, float))}
        out[key].update({k: cur[k] - base.get(k, 0.0) for k in cur if isinstance(cur[k], (int, float))})
        out[key]["name"] = cur["name"]
    return out


def merge_names(m):
    """Таблица по «человеческим» именам (последнее написание)."""
    out = {}
    for key, v in m.items():
        out[v["name"]] = v
    return out


def fmt(v, digits=1):
    s = f"{v:,.{digits}f}".replace(",", " ").replace(".", ",")
    return s.replace("-0,0", "0,0") if abs(v) < 0.05 else s


def share(v, tot):
    return v / tot * 100 if tot else 0.0


EXCL_TOKEN = "СБЕРБАНК"


def find_fund(m):
    """Ключ фонда для исключения: canon-ключи различаются между скриптами
    (СБЕРБАНКА в analyze, СБЕРБАНК в npf_pds_slides) — ищем по префиксу."""
    return next((k for k in m if k.startswith(EXCL_TOKEN)), None)


def main():
    argv = sys.argv[1:]
    excl = "--без-сбера" in argv           # режим: рынок без НПФ Сбербанка
    pos = [a for a in argv if not a.startswith("--")]
    path, out = pos[0], pos[1]
    x = load(path)
    names = list(x.keys())
    cur_sheet = names[0]                # самая свежая дата
    primary_date = primary_data_date(x[cur_sheet])
    report_date = primary_date or cur_sheet
    date_warning = None
    if primary_date and date_key(primary_date) != date_key(cur_sheet):
        date_warning = (f"Вкладка «{cur_sheet}» отличается от первичного заголовка: "
                        f"данные на {primary_date}. Для публикации используется дата заголовка.")
        print("WARNING:", date_warning)
    elif primary_date is None:
        date_warning = (f"Первичный заголовок даты на вкладке «{cur_sheet}» не найден; "
                        "используется техническое имя вкладки.")
        print("WARNING:", date_warning)
    prev_sheet = names[1] if len(names) > 1 else None
    pye_sheet = next(s for s in names if s.startswith("31.12") and s != cur_sheet)
    year = cur_sheet.split(".")[2]

    m_cur = metrics(x[cur_sheet])
    m_year = diff(m_cur, metrics(x[pye_sheet]))
    m_month = diff(m_cur, metrics(x[prev_sheet])) if prev_sheet else None

    # итог по рынку — из служебной строки «Итого» файла (не сумма, чтобы не терять фонды)
    t = market_line(x[cur_sheet])
    ty = market_line(x[pye_sheet])
    tm = market_line(x[prev_sheet]) if prev_sheet else None

    # режим «без Сбера»: Сбер исключается из каждого листа ещё на уровне метрик,
    # итог рынка = строка «Итого» − значения Сбера (остальные фонды = 100%).
    m_all = dict(m_cur)                    # полная база — для таблицы сравнения
    if excl:
        sb_key = find_fund(m_cur)
        sb_cur = m_cur.get(sb_key)
        sb_year = metrics(x[pye_sheet]).get(sb_key) or next(
            (v for k, v in metrics(x[pye_sheet]).items() if k.startswith(EXCL_TOKEN)), None)
        sb_prev = metrics(x[prev_sheet]).get(sb_key) if prev_sheet and sb_key else None
        if not (sb_cur and sb_year and (prev_sheet is None or sb_prev)):
            sys.exit(f"Фонд «{EXCL_TOKEN}» не найден в листах файла — режим --без-сбера невозможен")

        def minus_sb(mkt, sbm):
            return {k: v - sbm.get(k, 0.0) for k, v in mkt.items()}

        t = minus_sb(t, sb_cur)
        ty = minus_sb(ty, sb_year)
        if tm is not None:
            tm = minus_sb(tm, sb_prev)
        for m in (m_cur, m_year, m_month):
            if m is not None:
                m.pop(sb_key, None)
        # m_all оставляем со Сбером — нужен для таблицы сравнения

    mkt = dict(clients=t["clients"], contribs=t["contribs"], aum=t["aum"],
               repeat=t["repeat"], first=t["first"])
    mkt_y = {k: mkt[k] - ty[k] for k in mkt}
    mkt_m = {k: mkt[k] - tm[k] for k in mkt} if tm else None

    def table(mdict, mkt_tot, title, note, top=9):
        """Таблица: топ-9 по AUM + «Прочие» + итог по рынку (из строки «Итого»)."""
        rows = sorted(mdict.items(), key=lambda kv: -kv[1]["aum"])
        tc, tn, ta = mkt_tot["clients"], mkt_tot["contribs"], mkt_tot["aum"]
        lines = [f"### {title}\n", f"*{note}*", "",
                 "| НПФ | Прирост клиентов, тыс. | Доля, % | Новые взносы, млрд ₽ | Доля, % | Привлечённые AUM, млрд ₽ | Доля, % |",
                 "|---|---:|---:|---:|---:|---:|---:|"]
        shown = rows[:top]
        for k, v in shown:
            lines.append(f"| {v['name']} | {fmt(v['clients']/1000)} | {fmt(share(v['clients'],tc))} | "
                         f"{fmt(v['contribs']/1000)} | {fmt(share(v['contribs'],tn))} | "
                         f"{fmt(v['aum']/1000)} | {fmt(share(v['aum'],ta))} |")
        other = rows[top:]
        if other:
            oc, on, oa = (sum(v[k2] for _, v in other) for k2 in ("clients", "contribs", "aum"))
            lines.append(f"| Прочие ({len(other)} фондов) | {fmt(oc/1000)} | {fmt(share(oc,tc))} | "
                         f"{fmt(on/1000)} | {fmt(share(on,tn))} | {fmt(oa/1000)} | {fmt(share(oa,ta))} |")
        lines.append(f"| **Итого рынок** | **{fmt(tc/1000)}** | **100** | "
                     f"**{fmt(tn/1000)}** | **100** | **{fmt(ta/1000)}** | **100** |")
        return "\n".join(lines) + "\n"

    def alfa_rank(mdict, key, tot):
        rows = sorted(mdict.items(), key=lambda kv: -kv[1][key])
        for rank, (_, v) in enumerate(rows, 1):
            if "Альфа" in v["name"]:
                return rank, share(v[key], tot), len(rows)
        return None, 0.0, len(rows)

    def summary():
        checks = [(m_cur, "contribs", mkt["contribs"], "новые взносы с 01.01.2024"),
                  (m_year, "contribs", mkt_y["contribs"], "новые взносы за 2026 г."),
                  (m_year, "clients", mkt_y["clients"], "прирост клиентов за 2026 г."),
                  (m_cur, "aum", mkt["aum"], "привлечённые AUM с 01.01.2024")]
        if m_month:
            checks.append((m_month, "contribs", mkt_m["contribs"], "новые взносы за последний месяц"))
        bullets = [f"- {label}: **{r}-е место из {n}** (доля рынка {fmt(s)} %)."
                   for mdict, key, tot, label in checks for r, s, n in [alfa_rank(mdict, key, tot)] if r]
        return "**Позиция НПФ Альфа:**\n" + "\n".join(bullets) + "\n"

    def compare():
        """Таблица сдвига долей: рынок с Сбером vs рынок без Сбера.
        Доли «с Сбер» считаются от полной строки «Итого»; «без Сбер» — от остальных."""
        m_base = metrics(x[pye_sheet])          # накопление на 31.12 прошлого года
        # NB: t и ty на этом шаге уже «без Сбера» (minus_sb в основном блоке)
        t_w = {k: t[k] + sb_cur[k] for k in t}                          # накопл. Ито́го с Сбер
        y_tot = {k: t[k] - ty[k] for k in t}                            # YTD без Сбера
        y_tot_w = {k: y_tot[k] + (sb_cur[k] - sb_year.get(k, 0.0))     # YTD с Сбер
                   for k in y_tot}

        def rank_aum(m, k):                     # место фонда по накопл. AUM
            rows = sorted(m.items(), key=lambda kv: -kv[1]["aum"])
            return next(r for r, (kk, _) in enumerate(rows, 1) if kk == k)

        y_w = {k: m_all[k]["contribs"] - m_base.get(k, {}).get("contribs", 0.0)
               for k in m_all}                  # взносы YTD с Сбером
        y_no = {k: v["contribs"] for k, v in m_year.items()}
        rows = sorted((k for k in m_cur), key=lambda k: -m_cur[k]["aum"])
        lines = ["| НПФ | Взносы 2026, % с Сбер | % без Сбер | Δ, п.п. | "
                 "AUM с 2024%, с Сбер | % без Сбер | Δ, п.п. | Место по AUM: было → стало |",
                 "|---|---:|---:|---:|---:|---:|---:|:--:|"]
        for k in rows[:10]:
            v_c, v_a = y_w[k], m_all[k]["aum"]
            d_v = share(y_no[k], y_tot["contribs"]) - share(v_c, y_tot_w["contribs"])
            d_a = share(m_cur[k]["aum"], t["aum"]) - share(v_a, t_w["aum"])
            sh = f"{rank_aum(m_all, k)} → {rank_aum(m_cur, k)}"
            lines.append(f"| {m_cur[k]['name']} | {fmt(share(v_c, y_tot_w['contribs']))} | "
                         f"{fmt(share(y_no[k], y_tot['contribs']))} | {fmt(d_v, 2)} | "
                         f"{fmt(share(v_a, t_w['aum']))} | "
                         f"{fmt(share(m_cur[k]['aum'], t['aum']))} | {fmt(d_a, 2)} | {sh} |")
        sc = next((v for k, v in m_all.items() if k.startswith(EXCL_TOKEN)), None)
        sb_base = next((m_base[k]["contribs"] for k in m_base
                        if k.startswith(EXCL_TOKEN)), 0.0)
        if sc:
            y_sb = sc["contribs"] - sb_base
            lines.append(f"| {sc['name']} (исключён) | {fmt(share(y_sb, y_tot_w['contribs']))} | — | "
                         f"−{fmt(share(y_sb, y_tot_w['contribs']), 2)} | "
                         f"{fmt(share(sc['aum'], t_w['aum']))} | — | "
                         f"−{fmt(share(sc['aum'], t_w['aum']), 2)} | — |")
        return "\n".join(lines)

    md = [f"# Конкурентная среда по ПДС, {report_date}\n",
          f"Источник: `{path}`, лист {cur_sheet}; первичный заголовок даты: {report_date}. "
          "Показатели рассчитаны по правилам соответствующих граф; графа 7 — с начала текущего года.\n"]
    if date_warning:
        md.append(f"**Внимание к дате данных:** {date_warning}\n")
    if excl:
        md.append("**Вариант расчёта: рынок без НПФ Сбербанка** — Сбер исключён, "
                  "остальные фонды принимаются за 100% рынка.\n")
    md += [summary(), "",
           table(m_cur, mkt, f"Накоплено с 01.01.2024 на {report_date}" + (" (без Сбера)" if excl else ""),
                 "Топ-9 НПФ по AUM + прочие. Клиенты = заключённые − прекращённые договоры; новые взносы = сберегательные взносы граждан; AUM = поступившие средства − выплаты."),
           table(m_year, mkt_y, f"Прирост за {int(year)+2000} г." + (" (без Сбера)" if excl else ""),
                 f"Разность листов {cur_sheet} и {pye_sheet}.")]
    if m_month:
        md.append(table(m_month, mkt_m,
                        "Прирост за последний месяц" + (" (без Сбера)" if excl else ""),
                        f"Разность листов {cur_sheet} и {prev_sheet}."))

    if excl:
        md.append("\n## Сравнение: рынок с Сбером vs без Сбера\n")
        md.append(compare())

    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    print("OK ->", out)


if __name__ == "__main__":
    main()