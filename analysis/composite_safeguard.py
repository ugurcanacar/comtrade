"""EU safeguard investigation C/2026/6060 (composite input materials):
Turkey exposure analysis built from Eurostat Comext (DS-045409).

Writes an Excel workbook (sheet names in Turkish).
    python3 analysis/composite_safeguard.py [output.xlsx]
"""
import itertools
import json
import os
import sys
import time
import urllib.parse
import urllib.request

import pandas as pd

COMEXT = "https://ec.europa.eu/eurostat/api/comext/dissemination/statistics/1.0/data/DS-045409"

YEARS = ["2022", "2023", "2024", "2025"]
YTD_MONTHS = ["01", "02", "03", "04", "05", "06", "07", "08", "09"]
YTD_LABEL = "Oca-Eyl"

EU27 = ["AT", "BE", "BG", "HR", "CY", "CZ", "DK", "EE", "FI", "FR", "DE", "GR", "HU", "IE", "IT",
        "LV", "LT", "LU", "MT", "NL", "PL", "PT", "RO", "SK", "SI", "ES", "SE"]

# Scope from Section 1 of Notice C/2026/6060.
# tier "1"  = whole CN code in scope
# tier "2"  = "ex" code; the product named is the core of the CN line
# tier "3a" = "ex" code in a broad basket line; product has its own TARIC code(s), but Comext has no TARIC-level data
# tier "3b" = "ex" code in a broad basket line; no TARIC code given, product defined by description only
SCOPE = [
    # cn8, group, product, ex, taric (in scope), tier, note
    ("70191100", "GFR", "Cam elyaf – kırpılmış lif (chopped strands)", False, "Tamamı", "1", ""),
    ("70191200", "GFR", "Cam elyaf – fitil (rovings)", False, "Tamamı", "1", ""),
    ("70191400", "GFR", "Cam elyaf – keçe (mats, mekanik bağlı)", False, "Tamamı", "1", ""),
    ("70191500", "GFR", "Cam elyaf – keçe (mats, kimyasal bağlı)", False, "Tamamı", "1", ""),
    ("39073000", "CMR-ER", "Epoksi reçineleri", False, "Tamamı", "1", ""),
    ("29103000", "CMR-ER", "Epiklorohidrin (EPI)", False, "Tamamı", "1", ""),
    ("29171400", "CMR-UPR", "Maleik anhidrit (MAN)", False, "Tamamı", "1", ""),
    ("39079110", "CMR-UPR", "Doymamış polyester / vinil ester reçineleri (sıvı)", True,
     "3907 91 10 10, 3907 91 10 20", "2", ""),
    ("39079190", "CMR-UPR", "Doymamış polyester / vinil ester reçineleri (diğer)", True,
     "3907 91 90 20, 3907 91 90 30", "2", ""),
    ("29109000", "CMR-ER", "Epoksi reçine ile ilgili epoksitler (diğer epoksitler içinden)", True,
     "2910 90 00 05, 2910 90 00 07", "2", ""),
    ("29213099", "CMR-ER", "İzoforon diamin (IPDA) (diğer sikloalkan aminler içinden)", True,
     "2921 30 99 15", "2", ""),
    ("38249992", "CMR-ER", "Epoksi reçineleri ve IPDA karışımları (sıvı kimyasal müstahzarlar sepeti)", True,
     "3824 99 92 03 (IPDA karışımları, tamamı); 3824 99 92 96 (epoksi, tamamı); "
     "3824 99 92 99 (epoksi, yalnızca TARIC ek kodu 2554 ile beyan edilenler)", "3a",
     "Bildirimin (3) numaralı dipnotu: Parantez içinde hemen ardından TARIC ek kodu 2554 gelen TARIC kodu, "
     "ek koduyla birlikte tek bir tam tanım olarak değerlendirilir. Yani 3824 99 92 99 yalnızca 2554 ek koduyla "
     "beyan edildiğinde kapsamdadır; 3824 99 92 96 ve 03 ek kod şartı olmadan kapsamdadır. "
     "Bu CN kodu bildirimde iki kez geçer: epoksi reçineleri (96, 99) ve IPDA karışımları (03)."),
    ("38249993", "CMR-ER", "Epoksi reçineleri (katı kimyasal müstahzarlar sepeti)", True,
     "3824 99 93 10, 3824 99 93 11", "3a", ""),
    ("39119099", "CMR-ER", "IPDA içeren karışım/formülasyonlar (diğer polimerler sepeti)", True,
     "TARIC kodu verilmemiş", "3b", "Ürün yalnızca tanımla belirleniyor; gümrük verisinde ayrı izlenemez."),
    ("39072999", "CMR-ER", "IPDA içeren karışım/formülasyonlar (diğer polieterler sepeti)", True,
     "TARIC kodu verilmemiş", "3b", "Ürün yalnızca tanımla belirleniyor; gümrük verisinde ayrı izlenemez."),
    ("39093900", "CMR-ER", "IPDA içeren karışım/formülasyonlar (diğer amino reçineler sepeti)", True,
     "TARIC kodu verilmemiş", "3b", "Ürün yalnızca tanımla belirleniyor; gümrük verisinde ayrı izlenemez."),
]
TIER_LABEL = {"1": "1 - Tam CN kodu (kesin)",
              "2": "2 - ex kod, ürün CN satırının ana kısmı",
              "3a": "3a - ex kod, geniş sepet; TARIC kodu var ama veri yayımlanmıyor",
              "3b": "3b - ex kod, geniş sepet; TARIC kodu yok, yalnızca tanımla belirleniyor"}
TIERS_12 = ["1", "2"]
CODES = [s[0] for s in SCOPE]
SCOPE_DF = pd.DataFrame(SCOPE, columns=["cn8", "grup", "urun", "ex", "kapsamdaki_taric", "katman", "not"])


def comext(**filters):
    """Return (rows, labels) for a Comext query; rows are dicts with dimension codes and value."""
    params = [("format", "JSON")]
    for k, v in filters.items():
        for x in v if isinstance(v, (list, tuple)) else [v]:
            params.append((k, str(x)))
    url = COMEXT + "?" + urllib.parse.urlencode(params)
    for attempt in range(4):
        try:
            with urllib.request.urlopen(url, timeout=300) as r:
                d = json.load(r)
            break
        except Exception:
            if attempt == 3:
                raise
            time.sleep(5 * (attempt + 1))
    if "error" in d:
        raise RuntimeError(f"{d['error']} for {url}")
    dims, sizes = d["id"], d["size"]
    codes, labels = [], {}
    for dim in dims:
        cat = d["dimension"][dim]["category"]
        codes.append(sorted(cat["index"], key=cat["index"].get))
        labels[dim] = cat.get("label", {})
    rows = []
    vals = d.get("value", {})
    for flat, combo in enumerate(itertools.product(*[range(s) for s in sizes])):
        v = vals.get(str(flat))
        if v is None:
            continue
        row = {dim: codes[i][combo[i]] for i, dim in enumerate(dims)}
        row["value"] = v
        rows.append(row)
    return rows, labels


def to_df(rows):
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df = df.pivot_table(index=[c for c in df.columns if c not in ("indicators", "value")],
                        columns="indicators", values="value", aggfunc="sum").reset_index()
    df.columns.name = None
    df = df.rename(columns={"VALUE_IN_EUROS": "eur", "QUANTITY_IN_100KG": "q100kg"})
    if "q100kg" in df:
        df["ton"] = df["q100kg"] / 10
    return df


IND = ["VALUE_IN_EUROS", "QUANTITY_IN_100KG"]
LABELS = {}


def pull():
    print("annual TR / extra-EU ...", file=sys.stderr)
    rows, lab = comext(freq="A", reporter="EU27_2020", partner=["TR", "EXT_EU27_2020"], product=CODES,
                       flow=["1", "2"], indicators=IND, time=YEARS)
    LABELS.update(lab.get("product", {}))
    annual = to_df(rows)

    print("monthly YTD ...", file=sys.stderr)
    months = [f"{y}-{m}" for y in ("2025", "2026") for m in YTD_MONTHS]
    rows, _ = comext(freq="M", reporter="EU27_2020", partner=["TR", "EXT_EU27_2020"], product=CODES,
                     flow=["1", "2"], indicators=IND, time=months)
    monthly = to_df(rows)
    monthly["yil"] = monthly["time"].str[:4]
    ytd = monthly.groupby(["partner", "product", "flow", "yil"], as_index=False)[["eur", "ton"]].sum()

    print("partners 2025 ...", file=sys.stderr)
    plabels = {}
    part = []
    for code in CODES:
        rows, lab = comext(freq="A", reporter="EU27_2020", product=code, flow=["1", "2"],
                           indicators=IND, time=["2024", "2025"])
        plabels.update(lab.get("partner", {}))
        part.append(to_df(rows))
    partners = pd.concat(part, ignore_index=True)

    print("member states x TR ...", file=sys.stderr)
    rows, lab = comext(freq="A", reporter=EU27, partner="TR", product=CODES, flow="1",
                       indicators=IND, time="2025")
    members = to_df(rows)
    mlabels = lab.get("reporter", {})
    return annual, ytd, partners, plabels, members, mlabels


def short_name(name):
    """Drop Comext's historical qualifiers, e.g. 'Norway (incl. Svalbard ...)' -> 'Norway'."""
    if not isinstance(name, str):
        return name
    return name.split(" (incl.")[0].split(" (South Korea)")[0].strip()


def is_country(code):
    if code in EU27 or len(code) != 2:
        return False
    if code.startswith("Q") and code != "QA":  # confidential / stores / not specified
        return False
    return code not in ("XS",)


def build(annual, ytd, partners, plabels, members, mlabels):
    s = SCOPE_DF.copy()
    s["katman_aciklama"] = s["katman"].map(TIER_LABEL)
    s["cn_tanim"] = s["cn8"].map(LABELS)
    s = s[["cn8", "cn_tanim", "grup", "urun", "ex", "kapsamdaki_taric", "katman", "katman_aciklama", "not"]]

    def get(df, partner, flow, year, col="eur", ycol="time"):
        m = df[(df.partner == partner) & (df.flow == flow) & (df[ycol] == year)]
        return m.set_index("product")[col] if col in m else pd.Series(dtype=float)

    # --- TR <-> EU27 per code
    tr = s[["cn8", "grup", "urun", "katman"]].copy()
    for y in YEARS:
        tr[f"AB ithalat TR {y} (€)"] = tr.cn8.map(get(annual, "TR", "1", y))
    for y in YEARS:
        tr[f"AB ithalat TR {y} (ton)"] = tr.cn8.map(get(annual, "TR", "1", y, "ton"))
    tr[f"AB ithalat TR 2025 {YTD_LABEL} (€)"] = tr.cn8.map(get(ytd, "TR", "1", "2025", ycol="yil"))
    tr[f"AB ithalat TR 2026 {YTD_LABEL} (€)"] = tr.cn8.map(get(ytd, "TR", "1", "2026", ycol="yil"))
    for y in YEARS:
        tr[f"AB ihracat TR {y} (€)"] = tr.cn8.map(get(annual, "TR", "2", y))
    tr["Birim fiyat TR→AB 2025 (€/kg)"] = tr["AB ithalat TR 2025 (€)"] / (tr["AB ithalat TR 2025 (ton)"] * 1000)
    tr["Değişim 2022-25"] = tr["AB ithalat TR 2025 (€)"] / tr["AB ithalat TR 2022 (€)"] - 1
    tr[f"Değişim 2026/2025 {YTD_LABEL}"] = (tr[f"AB ithalat TR 2026 {YTD_LABEL} (€)"]
                                            / tr[f"AB ithalat TR 2025 {YTD_LABEL} (€)"] - 1)
    tr["TR lehine denge 2025 (€)"] = tr["AB ithalat TR 2025 (€)"].fillna(0) - tr["AB ihracat TR 2025 (€)"].fillna(0)

    # --- EU27 extra-EU trade per code
    ext = s[["cn8", "grup", "urun", "katman"]].copy()
    for y in YEARS:
        ext[f"AB dışı ithalat {y} (€)"] = ext.cn8.map(get(annual, "EXT_EU27_2020", "1", y))
    for y in YEARS:
        ext[f"AB dışı ithalat {y} (ton)"] = ext.cn8.map(get(annual, "EXT_EU27_2020", "1", y, "ton"))
    ext[f"AB dışı ithalat 2025 {YTD_LABEL} (ton)"] = ext.cn8.map(get(ytd, "EXT_EU27_2020", "1", "2025", "ton", "yil"))
    ext[f"AB dışı ithalat 2026 {YTD_LABEL} (ton)"] = ext.cn8.map(get(ytd, "EXT_EU27_2020", "1", "2026", "ton", "yil"))
    for y in YEARS:
        ext[f"AB dışı ihracat {y} (€)"] = ext.cn8.map(get(annual, "EXT_EU27_2020", "2", y))
    ext["Miktar artışı 2022-25"] = ext["AB dışı ithalat 2025 (ton)"] / ext["AB dışı ithalat 2022 (ton)"] - 1
    ext[f"Miktar artışı 2026/2025 {YTD_LABEL}"] = (ext[f"AB dışı ithalat 2026 {YTD_LABEL} (ton)"]
                                                   / ext[f"AB dışı ithalat 2025 {YTD_LABEL} (ton)"] - 1)
    for y in YEARS:
        ext[f"TR payı {y} (değer)"] = (tr.set_index("cn8")[f"AB ithalat TR {y} (€)"].reindex(ext.cn8).values
                                       / ext[f"AB dışı ithalat {y} (€)"].values)
    ext["TR payı 2025 (miktar)"] = (tr.set_index("cn8")["AB ithalat TR 2025 (ton)"].reindex(ext.cn8).values
                                    / ext["AB dışı ithalat 2025 (ton)"].values)
    ext[f"TR payı 2026 {YTD_LABEL} (değer)"] = (
        tr.set_index("cn8")[f"AB ithalat TR 2026 {YTD_LABEL} (€)"].reindex(ext.cn8).values
        / ext.cn8.map(get(ytd, "EXT_EU27_2020", "1", "2026", ycol="yil")).values)

    # --- suppliers / destinations 2025 (extra-EU countries)
    p = partners[partners.partner.map(is_country) & (partners.time == "2025")].copy()
    p["ulke"] = p.partner.map(plabels).map(short_name)
    supp_rows, dest_rows, rank_rows = [], [], []
    for code in CODES:
        for flow, bucket in (("1", supp_rows), ("2", dest_rows)):
            sub = p[(p["product"] == code) & (p.flow == flow)].sort_values("eur", ascending=False)
            total = sub.eur.sum()
            sub = sub.assign(pay=sub.eur / total, sira=range(1, len(sub) + 1))
            for _, r in sub.head(10).iterrows():
                bucket.append({"cn8": code, "sira": r.sira, "ulke_kodu": r.partner, "ulke": r.ulke,
                               "deger_eur": r.eur, "miktar_ton": r.get("ton"), "pay": r.pay})
            if flow == "1":
                t = sub[sub.partner == "TR"]
                top = sub.head(3)
                rank_rows.append({
                    "cn8": code,
                    "TR sırası": int(t.sira.iloc[0]) if len(t) else None,
                    "TR payı": float(t.pay.iloc[0]) if len(t) else 0.0,
                    "Tedarikçi ülke sayısı": len(sub),
                    "1. tedarikçi": f"{top.ulke.iloc[0]} ({top.pay.iloc[0]:.0%})" if len(top) > 0 else "",
                    "2. tedarikçi": f"{top.ulke.iloc[1]} ({top.pay.iloc[1]:.0%})" if len(top) > 1 else "",
                    "3. tedarikçi": f"{top.ulke.iloc[2]} ({top.pay.iloc[2]:.0%})" if len(top) > 2 else "",
                    "İlk 3 toplam payı": float(top.pay.sum()),
                })
    supp = pd.DataFrame(supp_rows).merge(s[["cn8", "urun"]], on="cn8")
    dest = pd.DataFrame(dest_rows).merge(s[["cn8", "urun"]], on="cn8")
    rank = s[["cn8", "urun", "katman"]].merge(pd.DataFrame(rank_rows), on="cn8")

    # --- member states importing from TR 2025
    m = members.copy()
    m["uye_ulke"] = m.reporter.map(mlabels).map(short_name)
    mem = m.pivot_table(index=["reporter", "uye_ulke"], columns="product", values="eur", aggfunc="sum")
    tier12 = [c for c in mem.columns if SCOPE_DF.set_index("cn8").katman[c] in TIERS_12]
    tier1 = [c for c in mem.columns if SCOPE_DF.set_index("cn8").katman[c] == "1"]
    mem.insert(0, "Katman 1+2 toplam (€)", mem[tier12].sum(axis=1))
    mem.insert(0, "Katman 1 toplam (€)", mem[tier1].sum(axis=1))
    mem = mem.sort_values("Katman 1+2 toplam (€)", ascending=False).reset_index()

    risk = risk_matrix(tr, ext, rank)
    return s, tr, ext, supp, dest, rank, mem, risk


def risk_matrix(tr, ext, rank):
    r = tr[["cn8", "grup", "urun", "katman", "AB ithalat TR 2025 (€)", f"AB ithalat TR 2026 {YTD_LABEL} (€)",
            f"Değişim 2026/2025 {YTD_LABEL}"]].copy()
    r = r.merge(rank[["cn8", "TR sırası", "TR payı", "1. tedarikçi"]], on="cn8")
    r = r.merge(ext[["cn8", "Miktar artışı 2022-25", f"Miktar artışı 2026/2025 {YTD_LABEL}"]], on="cn8")
    r["%3 eşiğinin altında mı?"] = r["TR payı"].fillna(0).lt(0.03).map({True: "Evet", False: "Hayır"})

    def level(row):
        v = row["AB ithalat TR 2025 (€)"] if pd.notna(row["AB ithalat TR 2025 (€)"]) else 0
        sh = row["TR payı"] if pd.notna(row["TR payı"]) else 0
        if row["katman"] == "3a":
            return "Belirsiz (3a: TARIC var, veri yok)"
        if row["katman"] == "3b":
            return "Belirsiz (3b: TARIC yok)"
        if v >= 5e6 and sh >= 0.03:
            return "Yüksek"
        if v >= 5e6 or sh >= 0.03:
            return "Orta"
        if v >= 1e5:
            return "Düşük"
        return "İhmal edilebilir"

    r["Risk düzeyi"] = r.apply(level, axis=1)
    order = {"Yüksek": 0, "Orta": 1, "Düşük": 2, "Belirsiz (3a: TARIC var, veri yok)": 3,
             "Belirsiz (3b: TARIC yok)": 4, "İhmal edilebilir": 5}
    r = r.sort_values(["Risk düzeyi", "AB ithalat TR 2025 (€)"], key=lambda c: c.map(order) if c.name == "Risk düzeyi" else -c.fillna(0))
    return r.reset_index(drop=True)


def tier_totals(tr, ext):
    out = []
    for label, tiers in (("Katman 1 (kesin kapsam)", ["1"]),
                         ("Katman 1+2 (makul üst sınır)", ["1", "2"]),
                         ("Katman 1+2+3a (TARIC'li sepet kodlar dahil)", ["1", "2", "3a"]),
                         ("Katman 1+2+3a+3b (azami, tüm sepet kodlar dahil)", ["1", "2", "3a", "3b"])):
        t = tr[tr.katman.isin(tiers)]
        e = ext[ext.katman.isin(tiers)]
        row = {"Senaryo": label}
        for y in YEARS:
            row[f"TR→AB {y} (€)"] = t[f"AB ithalat TR {y} (€)"].sum()
        row[f"TR→AB 2025 {YTD_LABEL} (€)"] = t[f"AB ithalat TR 2025 {YTD_LABEL} (€)"].sum()
        row[f"TR→AB 2026 {YTD_LABEL} (€)"] = t[f"AB ithalat TR 2026 {YTD_LABEL} (€)"].sum()
        row["AB→TR 2025 (€)"] = t["AB ihracat TR 2025 (€)"].sum()
        row["AB dışı ithalat 2025 (€)"] = e["AB dışı ithalat 2025 (€)"].sum()
        row["TR payı 2025"] = row["TR→AB 2025 (€)"] / row["AB dışı ithalat 2025 (€)"]
        out.append(row)
    return pd.DataFrame(out)


TOP_ROW = 14


def write(path, s, tr, ext, supp, dest, rank, mem, totals, risk):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    groups = tr.groupby("grup")[["AB ithalat TR 2025 (€)", "AB ithalat TR 2024 (€)"]].sum()

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame().to_excel(xw, sheet_name="Özet")
        totals.to_excel(xw, sheet_name="Özet", startrow=6, index=False)
        top_codes = tr[tr.katman.isin(TIERS_12)].sort_values("AB ithalat TR 2025 (€)", ascending=False)[
            ["cn8", "urun", "katman", "AB ithalat TR 2025 (€)", "AB ithalat TR 2025 (ton)",
             f"AB ithalat TR 2026 {YTD_LABEL} (€)", f"Değişim 2026/2025 {YTD_LABEL}"]]
        top_codes = top_codes.merge(rank[["cn8", "TR sırası", "TR payı"]], on="cn8")
        top_codes.to_excel(xw, sheet_name="Özet", startrow=TOP_ROW, index=False)

        risk.to_excel(xw, sheet_name="Risk Matrisi", index=False)
        s.to_excel(xw, sheet_name="Kapsam", index=False)
        tr.to_excel(xw, sheet_name="TR-AB27 Ticaret", index=False)
        ext.to_excel(xw, sheet_name="AB27 Dış Ticaret", index=False)
        rank.to_excel(xw, sheet_name="TR Konumu", index=False)
        supp.to_excel(xw, sheet_name="AB Tedarikçileri 2025", index=False)
        dest.to_excel(xw, sheet_name="AB İhracat Pazarları 2025", index=False)
        mem.to_excel(xw, sheet_name="Üye Ülkeler x TR 2025", index=False)
        pd.DataFrame({"Not": NOTES}).to_excel(xw, sheet_name="Yöntem ve Notlar", index=False)

        wb = xw.book
        ws = wb["Özet"]
        t1 = totals.iloc[0]
        t2 = totals.iloc[1]
        ws["A1"] = "AB Korunma Önlemi Soruşturması C/2026/6060 – Kompozit Üretim Girdileri: Türkiye İhracatına Etkisi"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = (f"2025'te AB27'nin Türkiye'den kesin kapsamdaki (katman 1) ithalatı "
                    f"{t1['TR→AB 2025 (€)'] / 1e6:,.1f} milyon €; ana kısmı kapsamda olan ex kodlar eklendiğinde (katman 1+2) "
                    f"{t2['TR→AB 2025 (€)'] / 1e6:,.1f} milyon €.")
        ws["A3"] = (f"Türkiye'nin AB dışı ithalattaki payı: katman 1'de %{t1['TR payı 2025'] * 100:.1f}, "
                    f"katman 1+2'de %{t2['TR payı 2025'] * 100:.1f}. "
                    f"2026 {YTD_LABEL}: katman 1+2 {t2[f'TR→AB 2026 {YTD_LABEL} (€)'] / 1e6:,.1f} milyon € "
                    f"(2025 aynı dönem {t2[f'TR→AB 2025 {YTD_LABEL} (€)'] / 1e6:,.1f} milyon €).")
        ws["A4"] = ("Grup bazında 2025 (tüm katmanlar, €): " + "; ".join(
            f"{g}: {v / 1e6:,.1f} mn" for g, v in groups["AB ithalat TR 2025 (€)"].items()))
        ws["A5"] = "Kaynak: Eurostat Comext DS-045409 (AB ithalat beyanları, CN8). Ayrıntı ve uyarılar 'Yöntem ve Notlar' sayfasında."
        ws.cell(row=6, column=1, value="Senaryolara göre risk altındaki Türkiye ihracatı").font = Font(bold=True)
        ws.cell(row=TOP_ROW, column=1, value="Kod bazında (katman 1+2), 2025 değerine göre sıralı").font = Font(bold=True)

        header_fill = PatternFill("solid", fgColor="1F4E78")
        for sheet in wb.worksheets:
            header_rows = [7, TOP_ROW + 1] if sheet.title == "Özet" else [1]
            for hr in header_rows:
                for c in sheet[hr]:
                    if c.value is not None:
                        c.font = Font(bold=True, color="FFFFFF")
                        c.fill = header_fill
                        c.alignment = Alignment(wrap_text=True, vertical="top")
            for col in range(1, sheet.max_column + 1):
                letter = get_column_letter(col)
                head = None
                for hr in header_rows:
                    v = sheet.cell(row=hr, column=col).value
                    if v is not None:
                        head = str(v)
                width = 14
                if head and any(k in head for k in ("urun", "ulke", "Not", "tanim", "Senaryo", "taric", "uye_ulke",
                                                     "tedarikçi", "Risk", "%3", "katman_aciklama", "kapsamdaki_taric", "not")):
                    width = 150 if head == "Not" else (70 if head == "not" else 40)
                sheet.column_dimensions[letter].width = width
                for row in sheet.iter_rows(min_row=2, min_col=col, max_col=col):
                    for c in row:
                        if head == "not" or head == "kapsamdaki_taric":
                            c.alignment = Alignment(wrap_text=True, vertical="top")
                        if isinstance(c.value, float):
                            h = (head or "").lower()
                            if "pay" in h or "değişim" in h or "artış" in h:
                                c.number_format = "0.0%"
                            elif "€/kg" in h:
                                c.number_format = "0.00"
                            else:
                                c.number_format = "#,##0"
            if sheet.title != "Özet":
                sheet.freeze_panes = "B2"
        ws.column_dimensions["A"].width = 40
        ws.column_dimensions["B"].width = 18


NOTES = [
    "KAPSAM: Ürün tanımı ve CN/TARIC kodları, Komisyon'un C/2026/6060 sayılı başlatma bildiriminin 1. bölümünden (kullanıcının sağladığı metin) alınmıştır.",
    "VERİ: Eurostat Comext DS-045409 (AB27 = EU27_2020). Türkiye'nin AB'ye ihracatı, AB'nin Türkiye'den ithalatı (ayna veri, flow=1) ile ölçülmüştür. Değerler € ve AB sınırında (ithalatta CIF) beyan edilen değerlerdir.",
    "DÖNEM: 2022-2025 yıllık ve 2026 Ocak-Eylül aylık veri. Cam elyaf CN kodları (7019 11/12/14/15) HS2022 ile geldiği için seri 2022'de başlatılmıştır.",
    "KATMANLAR: Comext 10 haneli TARIC düzeyinde veri vermez. 'ex' kodlar için CN8 değerinin tamamı raporlanmıştır, bu nedenle bu kodlar üst sınırdır.",
    "Katman 1 = tam CN kodu, kesin. Katman 2 = ex kod, ürün CN satırının ana kısmı (UPR/VER, IPDA, epoksitler).",
    "Katman 3a = geniş 'sepet' CN kodu (3824 99 92, 3824 99 93); kapsamdaki ürünün kendi TARIC kodu var, yani AB gümrük verisinde ayrı izlenebiliyor, ancak bu düzeyde veri kamuya açık değil.",
    "Katman 3b = geniş 'sepet' CN kodu (3911 90 99, 3907 29 99, 3909 39 00); bildirimde TARIC kodu verilmemiş, ürün (IPDA içeren karışım ve formülasyonlar) yalnızca tanımla belirleniyor ve hiçbir gümrük verisinde ayrı görünmez. Komisyon bu ürünlerin verisini muhtemelen firma soru formlarından toplayacaktır.",
    "Katman 3a ve 3b'de kapsamdaki ürünün CN satırı içindeki payı bilinmiyor ve muhtemelen küçük; bu kodlar ana senaryoya (katman 1+2) dahil edilmemiştir.",
    "TARIC EK KODU 2554: Bildirimin (3) numaralı dipnotuna göre, parantez içinde hemen ardından TARIC ek kodu 2554 gelen TARIC kodu, ek koduyla birlikte tek bir tam tanım olarak değerlendirilir. Bu nedenle 3824 99 92 99 yalnızca 2554 ek koduyla beyan edildiğinde kapsamdadır; ek kodun tanımladığı ürün TARIC veritabanından doğrulanamamıştır.",
    "Doğru kapsam payı için TÜİK'in 12 haneli GTİP ihracat verisi (ör. 3824.99.92, 2921.30.99 alt kırılımları) veya AB TARIC düzeyinde ithalat verisi (Surveillance) ile karşılaştırılması önerilir.",
    "TEDARİKÇİLER: Sıralama AB dışı ülkelerle sınırlıdır; gizli/belirtilmemiş ülke kodları (Q*) hariç tutulmuştur.",
    "KORUNMA ÖNLEMİ HUKUKU (değerlendirme için): Korunma önlemleri menşe ayrımı yapmadan (erga omnes) uygulanır; tipik biçimi ülke bazlı veya küresel tarife kontenjanı ve kontenjan üstü ek vergidir. DTÖ Korunma Önlemleri Anlaşması md. 9.1'e göre, ithalattaki payı %3'ü aşmayan gelişmekte olan ülkeler (toplamda %9'u aşmamak kaydıyla) muaf tutulabilir; 'TR Konumu' ve 'AB27 Dış Ticaret' sayfalarındaki paylar bu açıdan önemlidir.",
    "Gümrük Birliği Türkiye'yi AB korunma önlemlerinden otomatik olarak muaf tutmaz; örneğin AB'nin çelik korunma önlemi Türkiye menşeli ürünlere de uygulanmıştır. Türkiye'nin muafiyet/kontenjan durumu nihai tüzüğe bağlıdır.",
    "RİSK MATRİSİ: Yüksek = 2025'te TR→AB ≥ 5 milyon € ve AB dışı ithalatta TR payı ≥ %3; Orta = bu iki koşuldan biri; Düşük = ≥ 100 bin €; sepet kodlar (katman 3a ve 3b) 'Belirsiz' olarak ayrı işaretlenmiştir. Eşikler yalnızca önceliklendirme içindir.",
    "'Risk altındaki ticaret' bir maruziyet ölçüsüdür: önlemin biçimine (kontenjan miktarı, ek vergi oranı, ülke tahsisi) göre fiilen etkilenecek tutar daha düşük olabilir.",
]


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "reports/kompozit_korunma_TR_analizi.xlsx"
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    annual, ytd, partners, plabels, members, mlabels = pull()
    s, tr, ext, supp, dest, rank, mem, risk = build(annual, ytd, partners, plabels, members, mlabels)
    totals = tier_totals(tr, ext)
    write(out, s, tr, ext, supp, dest, rank, mem, totals, risk)
    print(risk.to_string())
    pd.set_option("display.width", 250)
    pd.set_option("display.max_columns", 30)
    print(totals.to_string())
    print(tr[["cn8", "katman"] + [f"AB ithalat TR {y} (€)" for y in YEARS]
             + [f"AB ithalat TR 2026 {YTD_LABEL} (€)", "AB ihracat TR 2025 (€)"]].to_string())
    print(rank.to_string())
    print(ext[["cn8", "AB dışı ithalat 2022 (ton)", "AB dışı ithalat 2025 (ton)", "Miktar artışı 2022-25",
               f"Miktar artışı 2026/2025 {YTD_LABEL}", "TR payı 2025 (değer)"]].to_string())
    print(mem.iloc[:10, :4].to_string())
    print("wrote", out)


if __name__ == "__main__":
    main()
