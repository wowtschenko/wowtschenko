# -*- coding: utf-8 -*-
"""
Сборщик HTML-сайта «Рынок НАПФ»: вычисляет данные из xlsx НАПФ,
встраивает их (+ логотипы в base64) в шаблон napf_site_template.html.

Использование:
  python build_napf_site.py <xlsx> <шаблон> <выходной .html>
"""
import base64
import json
import os
import sys

from npf_pds_analyze import load, metrics, diff, market_line, share

LOGO_DIR = "/Users/grigorijvovcenko/Documents/AI projects/Презентации_шаблон/НПФ_логотипы"
LOGOS = {
    "Сбербанк": "НПФ Сбербанка.jpg",
    "ВТБ": "НПФ ВТБ.jpg",
    "Газфонд": "ГазфондПН.jpg",
    "Альфа": "НПФ Альфа.jpg",
    "Т-Пенсия": "Т-Пенсия.jpg",
    "ПСБ": "НПФ ПСБ.jpg",
    "Совкомбанк": "НПФ Совкомбанк.jpg",
}

LBL = {"31.07.26": "Июль", "31.08.26": "Август", "30.09.26": "Сентябрь"}


def b64(path):
    with open(path, "rb") as f:
        return "data:image/jpeg;base64," + base64.b64encode(f.read()).decode()


def fund_row(v):
    return dict(
        name=str(v["name"]),
        clients=v["clients"], contribs=v["contribs"], aum=v["aum"],
        repeat=v["repeat"], first=v["first"], inflow=v["inflow"],
        payouts=v["payouts"], buyout=v["buyout"],
        contracts_new=v["contracts_new"], contracts_end=v["contracts_end"],
        employer=v["employer"],
    )


def main():
    xlsx, tpl_path, out_path = sys.argv[1], sys.argv[2], sys.argv[3]
    x = load(xlsx)
    names = list(x.keys())
    cur, prev, pye = names[0], names[1], next(
        s for s in names if s.startswith("31.12"))
    t = {s: market_line(x[s]) for s in names}
    KEYS = ("clients", "contribs", "aum", "repeat", "first", "inflow", "payouts", "buyout")
    mkt = {k: t[cur][k] for k in KEYS}
    mkt_y = {k: mkt[k] - t[pye][k] for k in KEYS}
    mkt_m = {k: mkt[k] - t[prev][k] for k in KEYS}

    def funds(mdict):
        return [fund_row(v) for v in sorted(mdict.values(), key=lambda v: -v["aum"])]

    m_cur = metrics(x[cur])
    data = dict(
        sheet=cur, prevSheet=prev, pyeSheet=pye,
        market=dict(total=mkt, year=mkt_y, month=mkt_m),
        periods=dict(
            total=funds(m_cur),
            year=funds(diff(m_cur, metrics(x[pye]))),
            month=funds(diff(m_cur, metrics(x[prev]))),
        ),
    )

    # помесячная динамика июль–сентябрь 2026
    bases = {"31.07.26": "30.06.26", "31.08.26": "31.07.26", "30.09.26": "31.08.26"}
    months = []
    for s in ("31.07.26", "31.08.26", "30.09.26"):
        dm = diff(metrics(x[s]), metrics(x[bases[s]]))
        mk = {k: t[s][k] - t[bases[s]][k] for k in KEYS}
        rows = []
        for v in dm.values():
            r = fund_row(v)
            r["repeat_share"] = (v["repeat"] / (v["repeat"] + v["first"]) * 100
                                 if v["repeat"] + v["first"] > 0 else None)
            rows.append(r)
        months.append(dict(sheet=s, label=LBL[s], market=mk, funds=rows))
    data["months"] = months

    # дельта долей года за последний месяц, п.п.
    m_year = diff(m_cur, metrics(x[pye]))
    m_year_prev = diff(metrics(x[prev]), metrics(x[pye]))
    toy = {k: mkt[k] - t[pye][k] for k in ("clients", "contribs", "aum")}
    topy = {k: t[prev][k] - t[pye][k] for k in ("clients", "contribs", "aum")}
    deltas = {}
    for k, v in m_year.items():
        pv = m_year_prev.get(k)
        if not pv:
            continue
        for key in ("clients", "contribs", "aum"):
            d = share(v[key], toy[key]) - share(pv[key], topy[key])
            deltas.setdefault(str(v["name"]), {})[key] = d
    data["shareDelta"] = deltas

    logos = {}
    for kw, fn in LOGOS.items():
        p = os.path.join(LOGO_DIR, fn)
        if os.path.exists(p):
            logos[kw] = b64(p)
    data["logos"] = logos

    with open(tpl_path, encoding="utf-8") as f:
        html = f.read()
    html = html.replace(
        "/*__DATA__*/", json.dumps(data, ensure_ascii=False))
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print("OK ->", out_path)


if __name__ == "__main__":
    main()
