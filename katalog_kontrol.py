import re
from pathlib import Path
import pandas as pd

INPUT_FILE = Path("5. Hafta Çarşamba İdeasoft ürün çektirme çalışması 09.12.26.xlsx")
SHEET_NAME = "Sayfa1"
OUTPUT_FILE = Path("ideasoft_teknik_parametre_denetim_raporu.xlsx")

# Teknik parametre olarak değerlendirilen kolonlar
VARIANT_NAME_COLS = [f"variantName{i}" for i in range(1, 6)]
VARIANT_VAL_COLS = [f"variantValue{i}" for i in range(1, 6)]
EXTRA_SPEC_COLS = ["details", "barcode", "dm3", "warranty"]

# Operasyonel / katalog bütünlüğü için kritik kolonlar
CRITICAL_COLS = [
    "stockCode",
    "label",
    "brand",
    "mainCategory",
    "category",
    "subCategory",
    "subCategoryDistCode",
    "rootProductStockCode",
    "buyingPrice",
    "price1",
    "currencyAbbr",
    "stockAmount",
    "stockType",
]


def is_empty(val) -> bool:
    if pd.isna(val):
        return True
    s = str(val).strip().lower()
    return s in {"", "-", "nan", "none", "null", "n/a", "yok"}


def normalize_diameter_format(val) -> str | None:
    """Örn: '0,8 mm', '1,8mm', '4,00 mm' -> '0.8 mm' gibi karşılaştırmalık standart form"""
    if is_empty(val):
        return None
    s = str(val).strip().lower().replace(",", ".")
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*(mm|cm|m)?\s*$", s)
    if not m:
        return s
    num = f"{float(m.group(1)):g}"
    unit = m.group(2) if m.group(2) else "mm"
    return f"{num} {unit}"


def audit_ideasoft_export(df: pd.DataFrame):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    missing_tech_reasons = []
    missing_critical_cols = []
    normalized_diameters = []
    label_has_diameter = []

    for _, row in df.iterrows():
        reasons = []

        # 1) variantName1 / variantValue1 kontrolü
        v1_name_empty = is_empty(row.get("variantName1"))
        v1_val_empty = is_empty(row.get("variantValue1"))

        if v1_name_empty and v1_val_empty:
            reasons.append("variantName1 & variantValue1 eksik (Çıkış Çapı yok)")
        elif v1_name_empty:
            reasons.append("variantName1 eksik")
        elif v1_val_empty:
            reasons.append("variantValue1 eksik (Çıkış çapı değeri boş)")

        # 2) varyant isim-değer eşleşme tutarsızlığı (isim var değer yok veya tersi)
        for i in range(1, 6):
            vn = row.get(f"variantName{i}")
            vv = row.get(f"variantValue{i}")
            if not is_empty(vn) and is_empty(vv):
                reasons.append(f"variantValue{i} eksik")
            elif is_empty(vn) and not is_empty(vv):
                reasons.append(f"variantName{i} eksik")

        # 3) details ve barcode kontrolü
        if is_empty(row.get("details")):
            reasons.append("details (teknik detay) boş")
        if is_empty(row.get("barcode")):
            reasons.append("barcode boş")

        missing_tech_reasons.append(" | ".join(reasons))

        # 4) Kritik katalog/fiyat/stok/ilişki alanları
        crit_missing = [c for c in CRITICAL_COLS if c in df.columns and is_empty(row.get(c))]
        missing_critical_cols.append(", ".join(crit_missing))

        # 5) Çıkış çapı standardizasyonu ve ürün adında (label) çap bilgisi var mı kontrolü
        norm_d = normalize_diameter_format(row.get("variantValue1"))
        normalized_diameters.append(norm_d if norm_d else "")

        label_text = str(row.get("label", ""))
        label_has_diameter.append(bool(re.search(r"(?:Ø|\b\d+[.,]\d+\s*mm\b)", label_text, re.IGNORECASE)))

    df["Eksik_Teknik_Parametre_Detay"] = missing_tech_reasons
    df["Eksik_Teknik_Sayisi"] = df["Eksik_Teknik_Parametre_Detay"].apply(
        lambda x: 0 if x == "" else len(x.split(" | "))
    )
    df["Eksik_Kritik_Alanlar"] = missing_critical_cols
    df["Cikis_Capi_Standart"] = normalized_diameters
    df["Label_Icinde_Cap_Var_Mi"] = label_has_diameter

    # Sorunlu satırlar: teknik parametre eksiği veya kritik alan eksiği olanlar
    actionable_df = df[
        (df["Eksik_Teknik_Sayisi"] > 0) | (df["Eksik_Kritik_Alanlar"] != "")
    ].copy()

    # Sütun bazlı özet tablo
    tracked_cols = [
        "stockCode",
        "label",
        "rootProductStockCode",
        "subCategoryDistCode",
        "buyingPrice",
        "price1",
        "stockAmount",
        "stockType",
        "variantName1",
        "variantValue1",
        "details",
        "barcode",
    ]
    summary_rows = []
    total = len(df)
    for col in tracked_cols:
        if col in df.columns:
            miss_cnt = df[col].apply(is_empty).sum()
            summary_rows.append({
                "Kolon": col,
                "Eksik_Adet": int(miss_cnt),
                "Toplam_Adet": int(total),
                "Eksik_Orani_%": round(miss_cnt / total * 100, 1) if total else 0.0,
            })

    summary_df = pd.DataFrame(summary_rows).sort_values(by="Eksik_Adet", ascending=False)
    return df, actionable_df, summary_df


def main():
    df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME)
    full_df, actionable_df, summary_df = audit_ideasoft_export(df)

    print(f"Toplam SKU satırı: {len(full_df)}")
    print(f"Aksiyon gerektiren satır sayısı: {len(actionable_df)}")
    print("\n--- Sütun Bazlı Eksiklik Özeti ---")
    print(summary_df.to_string(index=False))

    print("\n--- variantValue1 Format Dağılımı ---")
    print(full_df["variantValue1"].fillna("<BOŞ>").value_counts().to_string())

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Eksiklik_Ozeti", index=False)
        actionable_df.to_excel(writer, sheet_name="Eksik_Ve_Hatali_SKU", index=False)
        full_df.to_excel(writer, sheet_name="Tum_Veri_Denetim", index=False)

    print(f"\nRapor oluşturuldu: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()