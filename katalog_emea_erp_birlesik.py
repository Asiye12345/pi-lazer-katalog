import json
import re
from pathlib import Path
import pandas as pd

INPUT_FILE = Path("5. Hafta Çarşamba İdeasoft ürün çektirme çalışması 09.12.26.xlsx")
SHEET_NAME = "Sayfa1"
OUTPUT_EXCEL = Path("pi_lazer_emea_erp_katalog_cikti.xlsx")
OUTPUT_JSON = Path("pi_lazer_emea_erp_katalog.json")

TARGET_LANGS = ["tr", "en", "de", "ru"]

# Gereksiz görülen DistCode sütunları
IGNORED_DIST_COLS = {
    "brandDistCode",
    "categoryDistCode",
    "subCategoryDistCode",
    "mainCategoryDistCode",
}

# Teknik parametre etiket sözlüğü (TR -> EN, DE, RU)
PARAM_LABELS = {
    "ÇIKIŞ ÇAPI": {
        "tr": "Çıkış Çapı",
        "en": "Outlet Diameter",
        "de": "Austrittsdurchmesser",
        "ru": "Диаметр выходного отверстия",
    }
}

# Bilinen kategori/terim eşleşmeleri (katalog büyüdükçe kolayca genişletilebilir)
KNOWN_TRANSLATIONS = {
    "PRECITEC": {
        "tr": "PRECITEC",
        "en": "PRECITEC",
        "de": "PRECITEC",
        "ru": "PRECITEC",
    },
    "HAVA KANALSIZ (SINGLE)": {
        "tr": "Hava Kanalsız (Single)",
        "en": "Non-Air-Channel (Single)",
        "de": "Ohne Luftkanal (Single)",
        "ru": "Без воздушного канала (Single)",
    },
    "Avrupa Üretim": {
        "tr": "Avrupa Üretim",
        "en": "European Production",
        "de": "Europäische Fertigung",
        "ru": "Европейское производство",
    },
    "UzakDoğu Üretim": {
        "tr": "UzakDoğu Üretim",
        "en": "Far East Production",
        "de": "Fertigung Fernost",
        "ru": "Производство Дальний Восток",
    },
    'DE HP 1.5" DIŞI KONİK NOZUL': {
        "tr": 'DE HP 1.5" Dışı Konik Nozul',
        "en": 'DE HP 1.5" Outer Conical Nozzle',
        "de": 'DE HP 1.5" Außenkonusdüse',
        "ru": 'DE HP 1.5" Внешнее коническое сопло',
    },
    'DE HP 1.5" KROM KAPLI DIŞI UÇ KONİK NOZUL': {
        "tr": 'DE HP 1.5" Krom Kaplı Dışı Uç Konik Nozul',
        "en": 'DE HP 1.5" Chrome-Plated Outer Tip Conical Nozzle',
        "de": 'DE HP 1.5" Verchromte Außenkonusspitzendüse',
        "ru": 'DE HP 1.5" Хромированное внешнее коническое сопло',
    },
}

CRITICAL_COLS = [
    "stockCode",
    "label",
    "brand",
    "mainCategory",
    "category",
    "subCategory",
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


def clean_str(val) -> str:
    if is_empty(val):
        return ""
    return " ".join(str(val).strip().split())


def normalize_diameter(val) -> str:
    """'0,8 mm', '1,8mm', '4,00 mm' -> '0.8 mm'"""
    s = clean_str(val).lower().replace(",", ".")
    if not s:
        return ""
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*(mm|cm|m)?\s*$", s)
    if not m:
        return s
    num = f"{float(m.group(1)):g}"
    unit = m.group(2) if m.group(2) else "mm"
    return f"{num} {unit}"


def translate_known_text(text: str) -> dict[str, str]:
    """Bilinen kalıpları TR/EN/DE/RU döner; bilinmeyenlerde metni korur."""
    cleaned = clean_str(text)
    if not cleaned:
        return {lang: "" for lang in TARGET_LANGS}

    if cleaned in KNOWN_TRANSLATIONS:
        return KNOWN_TRANSLATIONS[cleaned]

    for k, mapping in KNOWN_TRANSLATIONS.items():
        if k.lower() == cleaned.lower():
            return mapping

    return {
        "tr": cleaned,
        "en": cleaned,
        "de": cleaned,
        "ru": cleaned,
    }


def translate_label_emea(label_tr: str, norm_diam: str) -> dict[str, str]:
    """Ürün adını (label_tr) kalıplara göre TR / EN / DE / RU dillerine çevirir."""
    cleaned = clean_str(label_tr)
    if not cleaned:
        return {lang: "" for lang in TARGET_LANGS}

    lower = cleaned.lower()

    if "krom kaplı" in lower:
        base = {
            "en": 'Precitec Chrome-Plated Outer Tip Conical Nozzle DE HP 1.5"',
            "de": 'Precitec Verchromte Außenkonusspitzendüse DE HP 1.5"',
            "ru": 'Precitec Хромированное внешнее коническое сопло DE HP 1.5"',
        }
    elif "alt." in lower or '1.5"' in lower or "nozul" in lower:
        base = {
            "en": 'Precitec Outer Conical Nozzle DE HP 1.5"',
            "de": 'Precitec Außenkonusdüse DE HP 1.5"',
            "ru": 'Precitec Внешнее коническое сопло DE HP 1.5"',
        }
    else:
        base = {
            "en": cleaned,
            "de": cleaned,
            "ru": cleaned,
        }

    suffixes = {"en": [], "de": [], "ru": []}
    if "avrupa üretim" in lower:
        suffixes["en"].append("European Production")
        suffixes["de"].append("Europäische Fertigung")
        suffixes["ru"].append("Европейское производство")
    elif "uzakdoğu üretim" in lower or "uzak doğu üretim" in lower:
        suffixes["en"].append("Far East Production")
        suffixes["de"].append("Fertigung Fernost")
        suffixes["ru"].append("Производство Дальний Восток")

    if norm_diam:
        suffixes["en"].append(f"Ø {norm_diam}")
        suffixes["de"].append(f"Ø {norm_diam}")
        suffixes["ru"].append(f"Ø {norm_diam}")

    if "/fe" in lower:
        suffixes["en"].append("/FE")
        suffixes["de"].append("/FE")
        suffixes["ru"].append("/FE")

    result = {"tr": cleaned}
    for lang in ["en", "de", "ru"]:
        extra = " - " + " | ".join(suffixes[lang]) if suffixes[lang] else ""
        result[lang] = f"{base[lang]}{extra}"

    return result


def process_catalog(df: pd.DataFrame):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # Gereksiz DistCode sütunlarını kaldır
    cols_to_drop = [c for c in df.columns if c in IGNORED_DIST_COLS]
    if cols_to_drop:
        df = df.drop(columns=cols_to_drop)

    audit_rows = []
    erp_rows = []
    emea_by_lang = {lang: [] for lang in TARGET_LANGS}
    json_records = []

    for idx, row in df.iterrows():
        sku = clean_str(row.get("stockCode"))
        parent_sku = clean_str(row.get("rootProductStockCode"))
        label_tr = clean_str(row.get("label"))
        brand_tr = clean_str(row.get("brand"))
        main_cat_tr = clean_str(row.get("mainCategory"))
        cat_tr = clean_str(row.get("category"))
        sub_cat_tr = clean_str(row.get("subCategory"))

        v1_name_raw = clean_str(row.get("variantName1"))
        v1_val_raw = clean_str(row.get("variantValue1"))
        norm_diam = normalize_diameter(v1_val_raw)

        # Teknik eksiklik tespiti
        tech_issues = []
        if is_empty(v1_name_raw) and is_empty(v1_val_raw):
            tech_issues.append("variantName1 & variantValue1 eksik (Çıkış Çapı yok)")
        else:
            if is_empty(v1_name_raw):
                tech_issues.append("variantName1 eksik")
            if is_empty(v1_val_raw):
                tech_issues.append("variantValue1 eksik (Çıkış çapı değeri boş)")

        for i in range(1, 6):
            vn = clean_str(row.get(f"variantName{i}"))
            vv = clean_str(row.get(f"variantValue{i}"))
            if vn and not vv:
                tech_issues.append(f"variantValue{i} eksik")
            elif vv and not vn:
                tech_issues.append(f"variantName{i} eksik")

        if is_empty(row.get("details")):
            tech_issues.append("details boş")
        if is_empty(row.get("barcode")):
            tech_issues.append("barcode boş")

        # Kritik ticari / kategori / ilişki eksikleri
        crit_missing = [c for c in CRITICAL_COLS if c in df.columns and is_empty(row.get(c))]

        # Entegrasyon hazırlık durumu: temel teknik varyant ve ticari alanlar tamamsa READY
        has_core_variant = not is_empty(v1_name_raw) and not is_empty(v1_val_raw)
        has_commercial = (
            not is_empty(row.get("buyingPrice"))
            and not is_empty(row.get("price1"))
            and not is_empty(row.get("stockAmount"))
            and not is_empty(row.get("stockType"))
        )
        sync_status = (
            "READY_FOR_ERP_ECOMMERCE"
            if (sku and has_core_variant and has_commercial)
            else "NEEDS_COMPLETION"
        )

        audit_rows.append({
            "satir_no": idx + 2,
            "stockCode": sku,
            "label": label_tr,
            "rootProductStockCode": parent_sku,
            "variantName1": v1_name_raw,
            "variantValue1": v1_val_raw,
            "cikis_capi_standart": norm_diam,
            "teknik_eksik_sayisi": len(tech_issues),
            "teknik_eksik_detay": " | ".join(tech_issues),
            "kritik_eksik_alanlar": ", ".join(crit_missing),
            "entegrasyon_durumu": sync_status,
        })

        # ERP / E-Ticaret standart satırı
        erp_record = {
            "sku": sku,
            "parent_sku": parent_sku,
            "item_type": "VARIANT" if parent_sku else "MAIN_OR_STANDALONE",
            "brand": brand_tr,
            "main_category_tr": main_cat_tr,
            "category_tr": cat_tr,
            "sub_category_tr": sub_cat_tr,
            "tech_param_name_tr": v1_name_raw,
            "tech_param_value_raw": v1_val_raw,
            "tech_param_value_std": norm_diam,
            "buying_price": row.get("buyingPrice"),
            "sale_price_1": row.get("price1"),
            "currency": clean_str(row.get("currencyAbbr")),
            "tax_rate": row.get("tax"),
            "stock_amount": row.get("stockAmount"),
            "stock_type": clean_str(row.get("stockType")),
            "barcode": clean_str(row.get("barcode")),
            "sync_status": sync_status,
        }
        erp_rows.append(erp_record)

        # EMEA Çok Dilli (TR, EN, DE, RU) karşılıkları
        param_tr_map = PARAM_LABELS.get(
            v1_name_raw.upper(),
            {lang: v1_name_raw for lang in TARGET_LANGS},
        )
        label_map = translate_label_emea(label_tr, norm_diam)
        main_cat_map = translate_known_text(main_cat_tr)
        cat_map = translate_known_text(cat_tr)
        sub_cat_map = translate_known_text(sub_cat_tr)

        for lang in TARGET_LANGS:
            emea_by_lang[lang].append({
                "lang": lang.upper(),
                "sku": sku,
                "parent_sku": parent_sku,
                "sync_status": sync_status,
                "label": label_map[lang],
                "main_category": main_cat_map[lang],
                "category": cat_map[lang],
                "sub_category": sub_cat_map[lang],
                "param_name": param_tr_map[lang],
                "param_value_std": norm_diam,
            })

        json_records.append({
            "erp_ecommerce": erp_record,
            "emea_i18n": {
                "sku": sku,
                "parent_sku": parent_sku,
                "sync_status": sync_status,
                "languages": {
                    lang: {
                        "label": label_map[lang],
                        "main_category": main_cat_map[lang],
                        "category": cat_map[lang],
                        "sub_category": sub_cat_map[lang],
                        "technical_parameters": {
                            param_tr_map[lang]: norm_diam
                        } if norm_diam else {},
                    }
                    for lang in TARGET_LANGS
                },
            },
        })

    audit_df = pd.DataFrame(audit_rows)
    erp_df = pd.DataFrame(erp_rows)
    emea_dfs = {lang: pd.DataFrame(emea_by_lang[lang]) for lang in TARGET_LANGS}
    needs_completion_df = audit_df[audit_df["entegrasyon_durumu"] == "NEEDS_COMPLETION"].copy()

    status_summary_df = (
        audit_df["entegrasyon_durumu"]
        .value_counts()
        .reset_index()
        .rename(columns={"entegrasyon_durumu": "durum", "count": "sku_adedi"})
    )

    return audit_df, needs_completion_df, erp_df, emea_dfs, status_summary_df, json_records


def main():
    df = pd.read_excel(INPUT_FILE, sheet_name=SHEET_NAME)
    audit_df, needs_completion_df, erp_df, emea_dfs, status_summary_df, json_records = process_catalog(df)

    print("Toplam SKU:", len(audit_df))
    print("\n--- Entegrasyon Hazırlık Özeti ---")
    print(status_summary_df.to_string(index=False))

    print("\n--- Tamamlanması Gereken (NEEDS_COMPLETION) SKU'lar ---")
    print(
        needs_completion_df[
            ["stockCode", "label", "kritik_eksik_alanlar", "teknik_eksik_detay"]
        ].to_string(index=False)
    )

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        status_summary_df.to_excel(writer, sheet_name="Hazirlik_Ozeti", index=False)
        needs_completion_df.to_excel(writer, sheet_name="Eksik_15_SKU", index=False)
        audit_df.to_excel(writer, sheet_name="Teknik_Denetim", index=False)
        erp_df.to_excel(writer, sheet_name="ERP_Eticaret_Standart", index=False)
        for lang in TARGET_LANGS:
            emea_dfs[lang].to_excel(writer, sheet_name=f"EMEA_{lang.upper()}", index=False)

    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(json_records, f, ensure_ascii=False, indent=2)

    print(f"\nExcel çıktı güncellendi: {OUTPUT_EXCEL}")
    print(f"JSON çıktı güncellendi: {OUTPUT_JSON}")


if __name__ == "__main__":
    main()