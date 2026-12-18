"""
AI ANALİZ – Arvento Teknik Performans Raporu anomali motoru (v0.1)

Akış:  rapor oku -> temizle -> marka/model grubu -> anomali bul -> Excel + mail özeti
Kullanım: python analiz_motoru.py <rapor.xlsx> <cikti_klasoru>
"""
import re
import sys
import json
from pathlib import Path

import numpy as np
import pandas as pd

# ------------------------------------------------------------------ AYARLAR
AYAR = {
    "min_mesafe_km": 300,          # bu km altı araç kıyaslanmaz (az kullanım, oran yanıltır)
    "min_grup_arac": 5,            # grupta en az bu kadar geçerli araç yoksa grup atlanır
    "robust_z_esik": 3.0,          # median/MAD tabanlı z-skoru eşiği
    "min_sapma_yuzde": 30,         # ayrıca grup medyanından en az %30 fazla olmalı
    "rolanti_oran_min_puan": 8,    # rölanti payı grup medyanından en az 8 puan fazla olmalı
    "kritik_sapma_yuzde": 60,      # bunun üstü 🔴, altı 🟠
    "mail_max_satir": 5,           # mail gövdesinde en fazla kaç araç
}

# km bazlı tüketimin anlamsız olduğu iş makineleri: sadece rölanti payına bakılır
IS_MAKINESI_MARKA = {"JCB", "HİDROMEK", "HIDROMEK", "CASE", "CAT", "CATERPILLAR",
                     "HITACHI", "BOBCAT", "KOMATSU", "VOLVO CE"}

KOLON = {
    "Cihaz Numarası": "cihaz",
    "Plaka": "plaka",
    "Ortalama Hız (km/h)": "ort_hiz",
    "Maksimum Hız (km/h)": "max_hiz",
    "Ortalama RPM": "rpm",
    "Mesafe (km)": "km",
    "Toplam Yakıt Tüketimi (lt)": "yakit",
    "Sürüş Tüketimi": "surus_yakit",
    "Rölanti Tüketimi": "rolanti_yakit",
    "Ortalama Yakıt Tüketimi (lt/100km)": "lt100",
    "Araç Markası": "marka",
    "Araç Modeli": "model",
}


# ------------------------------------------------------------------ 1. OKUMA
def raporu_oku(yol):
    ham = pd.read_excel(yol, header=None)
    baslik = str(ham.iloc[0, 0])
    m = re.search(r"\((\d{2}\.\d{2}\.\d{4}).*?-\s*(\d{2}\.\d{2}\.\d{4})", baslik)
    donem = f"{m.group(1)} – {m.group(2)}" if m else "Bilinmiyor"

    # başlık satırını "Plaka" kelimesinden bul (Arvento satır kaydırırsa kırılmasın)
    hdr = ham.index[ham.apply(lambda r: r.astype(str).str.strip().eq("Plaka").any(), axis=1)][0]
    df = pd.read_excel(yol, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.rename(columns=KOLON)
    for c in KOLON.values():           # Arvento bazı raporlarda marka/model vermiyor
        if c not in df.columns:
            df[c] = pd.NA
    df = df[list(KOLON.values())]
    df = df[df["plaka"].notna()].copy()               # alttaki toplam satırı vb.
    for c in ["marka", "model", "plaka"]:
        df[c] = df[c].astype("string").str.strip().str.upper()
    return df, donem


# ------------------------------------------------------------------ 2. TEMİZLEME
def temizle(df):
    df["durum"] = "Analiz edildi"
    df.loc[df["marka"].isna() | df["model"].isna(), "durum"] = "Marka/model yok – atlandı"
    df.loc[df["yakit"].isna() & df["durum"].eq("Analiz edildi"), "durum"] = "Yakıt verisi yok (CAN) – atlandı"
    df["is_makinesi"] = df["marka"].isin(IS_MAKINESI_MARKA)
    az = (df["km"] < AYAR["min_mesafe_km"]) & ~df["is_makinesi"] & df["durum"].eq("Analiz edildi")
    df.loc[az, "durum"] = f"{AYAR['min_mesafe_km']} km altı – atlandı"
    df["grup"] = df["marka"] + " " + df["model"]
    df["rolanti_pay"] = (df["rolanti_yakit"] / df["yakit"] * 100).round(1)
    return df


# ------------------------------------------------------------------ 3. ANOMALİ
def robust_z(s):
    med = s.median()
    mad = (s - med).abs().median()
    if not mad or np.isnan(mad):
        return pd.Series(0.0, index=s.index)
    return 0.6745 * (s - med) / mad


def anomali_bul(df):
    gecerli = df["durum"].eq("Analiz edildi")
    n = df[gecerli].groupby("grup")["plaka"].transform("count")
    df.loc[gecerli, "grup_arac"] = n
    kucuk = gecerli & (df["grup_arac"] < AYAR["min_grup_arac"])
    df.loc[kucuk, "durum"] = f"Grupta {AYAR['min_grup_arac']}'ten az araç – atlandı"
    gecerli = df["durum"].eq("Analiz edildi")

    for col in ["grup_med_lt100", "z_lt100", "sapma_lt100", "grup_med_rolanti", "z_rolanti", "fark_rolanti"]:
        df[col] = np.nan

    # --- veri sağlığı: fiziksel olarak imkânsız / sensör hatası gibi duran değerler
    # anomali sayılmaz, "Veri şüpheli" olarak ayrı raporlanır (sürücüye değil yöneticiye)
    med_g = df[gecerli].groupby("grup")["lt100"].transform("median").reindex(df.index)
    supheli = gecerli & (
        (df["rolanti_pay"] > 100) |
        (df["rolanti_yakit"] > df["yakit"]) |
        (~df["is_makinesi"] & (df["lt100"] < 0.5 * med_g)) |
        (~df["is_makinesi"] & (df["lt100"] > 4 * med_g))
    )
    df.loc[supheli, "durum"] = "Veri şüpheli (sensör/CAN) – kontrol"
    gecerli = df["durum"].eq("Analiz edildi")

    for g, idx in df[gecerli].groupby("grup").groups.items():
        sub = df.loc[idx]
        if not sub["is_makinesi"].iloc[0]:
            med = sub["lt100"].median()
            df.loc[idx, "grup_med_lt100"] = med
            df.loc[idx, "z_lt100"] = robust_z(sub["lt100"]).round(2)
            df.loc[idx, "sapma_lt100"] = ((sub["lt100"] / med - 1) * 100).round(0)
        medr = sub["rolanti_pay"].median()
        df.loc[idx, "grup_med_rolanti"] = medr
        df.loc[idx, "z_rolanti"] = robust_z(sub["rolanti_pay"]).round(2)
        df.loc[idx, "fark_rolanti"] = (sub["rolanti_pay"] - medr).round(1)

    a = AYAR
    df["anomali_tuketim"] = (df["z_lt100"] >= a["robust_z_esik"]) & (df["sapma_lt100"] >= a["min_sapma_yuzde"])
    df["anomali_rolanti"] = (df["z_rolanti"] >= a["robust_z_esik"]) & (df["fark_rolanti"] >= a["rolanti_oran_min_puan"])
    df["anomali"] = df["anomali_tuketim"] | df["anomali_rolanti"]

    def seviye(r):
        if not r["anomali"]:
            return ""
        kritik = (r["anomali_tuketim"] and r["sapma_lt100"] >= a["kritik_sapma_yuzde"]) or \
                 (r["anomali_rolanti"] and r["fark_rolanti"] >= 2 * a["rolanti_oran_min_puan"])
        return "KRİTİK" if kritik else "DİKKAT"

    df["seviye"] = df.apply(seviye, axis=1)
    # sıralama puanı: en çarpıcı olan en üstte
    df["skor"] = df[["z_lt100", "z_rolanti"]].max(axis=1).where(df["anomali"], 0)
    return df


# ------------------------------------------------------------------ 4. MAİL ÖZETİ
def yuzde_ek(n):
    """%60'ı, %34'ü, %51'i, %49'u ... (iyelik eki, son okunan sözcüğe göre)"""
    n = int(round(n))
    birler = {1: "i", 2: "si", 3: "ü", 4: "ü", 5: "i", 6: "sı", 7: "si", 8: "i", 9: "u"}
    onlar = {1: "u", 2: "si", 3: "u", 4: "ı", 5: "si", 6: "ı", 7: "i", 8: "i", 9: "ı"}
    if n % 10:
        ek = birler[n % 10]
    elif n % 100:
        ek = onlar[(n // 10) % 10]
    else:
        ek = "ü" if n else "ı"
    return f"%{n}'{ek}"


def satir_metni(r):
    parcalar = []
    if r["anomali_tuketim"]:
        parcalar.append(f"{r['lt100']:.1f} Lt/100 km – aynı modelin ortalaması {r['grup_med_lt100']:.1f}, "
                        f"yani <b>%{r['sapma_lt100']:.0f} fazla</b>")
    if r["anomali_rolanti"]:
        parcalar.append(f"rölanti yakıtı toplamın <b>{yuzde_ek(r['rolanti_pay'])}</b> "
                        f"(model ortalaması %{r['grup_med_rolanti']:.0f})")
    return "; ".join(parcalar)


def mail_olustur(df, donem, birim="Tüm Filo"):
    an = df[df["anomali"]].sort_values(["seviye", "skor"], ascending=[False, False])
    n_an, n_ok = len(an), int(df["durum"].eq("Analiz edildi").sum())
    konu = (f"⚠️ {birim} – {donem}: {n_an} araçta tüketim anomalisi" if n_an
            else f"✅ {birim} – {donem}: anomali yok")

    satirlar = []
    for _, r in an.head(AYAR["mail_max_satir"]).iterrows():
        ikon = "🔴" if r["seviye"] == "KRİTİK" else "🟠"
        satirlar.append(f"<p style='margin:6px 0'>{ikon} <b>{r['plaka']}</b> "
                        f"<span style='color:#666'>({r['marka'].title()} {r['model'].title()})</span>: "
                        f"{satir_metni(r)}</p>")
    kalan = n_an - AYAR["mail_max_satir"]
    if kalan > 0:
        satirlar.append(f"<p style='margin:6px 0;color:#666'>+ {kalan} araç daha (ekteki listede)</p>")

    html = f"""<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#1b2a41;max-width:620px">
<div style="background:#1b2a41;color:#fff;padding:12px 16px;border-bottom:3px solid #c9a227">
<b>AI ANALİZ</b> · Yakıt & Rölanti Kontrolü · {donem}</div>
<div style="padding:14px 16px;border:1px solid #e3e6ea;border-top:none">
<p style="margin:0 0 10px">{n_ok} araç kendi marka/modeliyle kıyaslandı, <b>{n_an} araçta</b> anormal değer bulundu.</p>
{''.join(satirlar)}
<p style="margin:14px 0 0;padding:10px;background:#eef6f6;border-left:3px solid #1a8c8c">
<b>Öneri:</b> 🔴 araçların yakıt alım kayıtları ve sürücü rölanti alışkanlığı bu hafta kontrol edilsin.</p>
<p style="margin:10px 0 0;font-size:12px;color:#888">Detaylı tablo ektedir. Bu mail otomatik oluşturulmuştur.</p>
</div></div>"""
    return konu, html


# ------------------------------------------------------------------ 5. EXCEL
def excel_yaz(df, donem, yol):
    goster = {"plaka": "Plaka", "marka": "Marka", "model": "Model", "km": "Mesafe (km)",
              "yakit": "Toplam Yakıt (lt)", "lt100": "Lt/100 km", "grup_med_lt100": "Model Medyanı Lt/100",
              "sapma_lt100": "Sapma %", "rolanti_yakit": "Rölanti Yakıtı (lt)", "rolanti_pay": "Rölanti Payı %",
              "grup_med_rolanti": "Model Medyanı Rölanti %", "seviye": "Seviye", "durum": "Durum"}
    an = df[df["anomali"]].sort_values(["seviye", "skor"], ascending=[False, False])[list(goster)].rename(columns=goster)
    tum = df[list(goster)].rename(columns=goster)

    ozet = (df[df["durum"].eq("Analiz edildi")].groupby("grup")
            .agg(Araç=("plaka", "count"), Medyan_Lt100=("lt100", "median"),
                 Medyan_Rölanti_Pay=("rolanti_pay", "median"), Anomali=("anomali", "sum"))
            .sort_values("Araç", ascending=False).reset_index().rename(columns={"grup": "Marka / Model"}))
    ozet["Medyan_Lt100"] = ozet["Medyan_Lt100"].round(2)

    atlanan = df["durum"].value_counts().rename_axis("Durum").reset_index(name="Araç Sayısı")

    with pd.ExcelWriter(yol, engine="openpyxl") as xw:
        an.to_excel(xw, "Anomaliler", index=False, startrow=2)
        ozet.to_excel(xw, "Model Özeti", index=False, startrow=2)
        tum.to_excel(xw, "Tüm Araçlar", index=False, startrow=2)
        atlanan.to_excel(xw, "Veri Kalitesi", index=False, startrow=2)

    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = load_workbook(yol)
    lacivert, altin = "1B2A41", "C9A227"
    renk = {"KRİTİK": "F8D7DA", "DİKKAT": "FFE8CC"}
    for ws in wb:
        ws["A1"] = f"AI ANALİZ – {ws.title} · {donem}"
        ws["A1"].font = Font(bold=True, size=13, color=lacivert)
        for c in ws[3]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=lacivert)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[3].height = 32
        ws.freeze_panes = "A4"
        for i, col in enumerate(ws.columns, 1):
            w = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[2:])
            ws.column_dimensions[get_column_letter(i)].width = min(max(w + 2, 10), 38)
        hdrs = [c.value for c in ws[3]]
        if "Seviye" in hdrs:
            si = hdrs.index("Seviye") + 1
            for row in ws.iter_rows(min_row=4):
                v = row[si - 1].value
                if v in renk:
                    for c in row:
                        c.fill = PatternFill("solid", fgColor=renk[v])
        ws.sheet_properties.tabColor = altin
    wb.save(yol)


# ------------------------------------------------------------------ ÇALIŞTIR
def calistir(rapor, cikti):
    cikti = Path(cikti); cikti.mkdir(parents=True, exist_ok=True)
    df, donem = raporu_oku(rapor)
    df = anomali_bul(temizle(df))
    konu, html = mail_olustur(df, donem)
    ay = donem.split("–")[0].strip().replace(".", "-")
    excel_yaz(df, donem, cikti / f"AI_Analiz_Detay_{ay}.xlsx")
    (cikti / "mail_onizleme.html").write_text(f"<p><b>Konu:</b> {konu}</p>{html}", encoding="utf-8")
    ozet = {"donem": donem, "toplam": len(df), "analiz": int(df["durum"].eq("Analiz edildi").sum()),
            "anomali": int(df["anomali"].sum()), "kritik": int(df["seviye"].eq("KRİTİK").sum()),
            "durumlar": df["durum"].value_counts().to_dict(), "konu": konu}
    print(json.dumps(ozet, ensure_ascii=False, indent=2))
    return df


if __name__ == "__main__":
    calistir(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "cikti")
