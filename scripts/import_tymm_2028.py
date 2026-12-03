"""TYMM_Lise_9-12_Mufredat_Tablosu_2026_v2.xlsx dosyasından 2028 YKS müfredatını üretir.

Kaynak Excel'deki 'Alt Konu Takip' (828 resmî alt konu) ve 'Tüm Müfredat'
(183 resmî tema/ünite) sekmelerini doğrudan okuyarak sınıf ve resmî tema
sırasını bozmadan data/mufredat_2028.json dosyasını oluşturur:
- Matematik ve Geometri tek 'Matematik' dersi altında atlamasız sıralanır.
- Kimya, Biyoloji, Türk Dili ve Edebiyatı ve İngilizce'deki anlamlı
  'Bölüm / Kategori' değerleri 'bolum' alanına aktarılır ('İçerik Çerçevesi'
  yazan derslerde boş bırakılır).
- TYT Türkçe: 9-12. sınıf 'Dil Bilgisi / Dil Yapıları' + 9. sınıf 'Edebî Kavramlar
  ve Tahlil' alt konuları.
- AYT Türk Dili ve Edebiyatı: 9-12. sınıf 'Metin Türleri' + 'Edebî Kavramlar ve
  Tahlil' alt konuları ('Üretim Becerileri' hariç).
- YDT İngilizce: tamamen v2'deki resmî 9-12. sınıf TYMM İngilizce (30 tema,
  157 alt konu).
- Excel'de yer almayan seçmeli AYT Felsefe Grubu (Mantık, Psikoloji, Sosyoloji)
  ve YDT Diğer Diller mevcut 2028 verisinden korunur.
"""

from __future__ import annotations

import argparse
import json
from collections import OrderedDict
from pathlib import Path
from typing import Callable
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_JSON_PATH = ROOT / "data" / "mufredat_2028.json"
DEFAULT_XLSX_PATH = Path("/tmp/TYMM_Lise_9-12_Mufredat_Tablosu_2026_v2.xlsx")

GENERIC_CATEGORY = "İçerik Çerçevesi"
EXCLUDED_TDE_CATEGORY = "Üretim Becerileri"


def clean_str(val) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split())


def load_v2_workbook(xlsx_path: Path) -> tuple[dict[tuple[str, str, int], dict], list[dict]]:
    """'Tüm Müfredat' ünite özetlerini ve 'Alt Konu Takip' alt konu satırlarını yükler."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)

    if "Tüm Müfredat" not in wb.sheetnames or "Alt Konu Takip" not in wb.sheetnames:
        raise ValueError("Excel dosyasında 'Tüm Müfredat' ve 'Alt Konu Takip' sekmeleri bulunmalıdır.")

    unit_meta: dict[tuple[str, str, int], dict] = {}
    ws_all = wb["Tüm Müfredat"]
    for row in list(ws_all.iter_rows(values_only=True))[4:]:
        if not row or not row[0] or not row[1]:
            continue
        sinif = clean_str(row[0])
        ders = clean_str(row[1])
        sira = int(float(row[2]))
        tema = clean_str(row[3])
        icerik = clean_str(row[4])
        saat = int(float(row[6])) if len(row) > 6 and row[6] not in (None, "") else None
        key = (sinif, ders, sira)
        if key in unit_meta:
            raise ValueError(f"Mükerrer ünite satırı ('Tüm Müfredat'): {key}")
        unit_meta[key] = {
            "sinif": sinif,
            "ders": ders,
            "sira": sira,
            "tema": tema,
            "icerik": icerik,
            "saat": saat,
        }

    subtopics: list[dict] = []
    ws_sub = wb["Alt Konu Takip"]
    for idx, row in enumerate(list(ws_sub.iter_rows(values_only=True))[4:], start=1):
        if not row or not row[0] or not row[1]:
            continue
        sinif = clean_str(row[0])
        ders = clean_str(row[1])
        sira = int(float(row[2]))
        tema = clean_str(row[3])
        kategori = clean_str(row[4])
        alt_konu = clean_str(row[5])
        saat = int(float(row[6])) if len(row) > 6 and row[6] not in (None, "") else None
        key = (sinif, ders, sira)
        if key not in unit_meta:
            raise ValueError(f"'Alt Konu Takip' satırı 'Tüm Müfredat' ile eşleşmedi: {key}")
        subtopics.append(
            {
                "row_idx": idx,
                "sinif": sinif,
                "ders": ders,
                "sira": sira,
                "tema": tema,
                "kategori": kategori,
                "alt_konu": alt_konu,
                "saat": saat or unit_meta[key]["saat"],
                "unit_icerik": unit_meta[key]["icerik"],
            }
        )

    return unit_meta, subtopics


def format_kazanim(sub: dict, extra_prefix: str = "") -> str:
    parts = [f"[TYMM 2026 · {sub['sinif']} · {sub['ders']}]"]
    if extra_prefix:
        parts.append(extra_prefix)
    if sub["kategori"] and sub["kategori"] != GENERIC_CATEGORY:
        parts.append(f"Bölüm: {sub['kategori']}.")
    if sub["unit_icerik"]:
        parts.append(f"Ünite İçerik Çerçevesi: {sub['unit_icerik']}")
    if sub["saat"]:
        parts.append(f"(Resmî ünite süresi: {sub['saat']} ders saati)")
    return " ".join(parts)


def build_2028_topics(xlsx_path: Path, existing_json_path: Path) -> list[dict]:
    unit_meta, all_subtopics = load_v2_workbook(xlsx_path)
    existing_data = json.loads(existing_json_path.read_text(encoding="utf-8"))
    existing_topics = existing_data["topics"]

    # (sinif, ders, sira) -> [subtopic rows in official workbook order]
    grouped_subs: dict[tuple[str, str, int], list[dict]] = OrderedDict()
    for sub in all_subtopics:
        grouped_subs.setdefault((sub["sinif"], sub["ders"], sub["sira"]), []).append(sub)

    covered_units: set[tuple[str, str, int]] = set()
    covered_row_ids: set[int] = set()

    tyt_items: list[dict] = []
    ayt_items: list[dict] = []
    ydt_items: list[dict] = []

    def add_course(
        target_list: list[dict],
        session: str,
        puan_turu: str,
        test_grubu: str,
        app_ders: str,
        excel_ders: str,
        grades: list[str],
        sira_filter: set[int] | None = None,
        row_filter: Callable[[dict], bool] | None = None,
        extra_prefix: str = "",
    ) -> None:
        for sinif in grades:
            matching_keys = sorted(
                (k for k in unit_meta if k[0] == sinif and k[1] == excel_ders),
                key=lambda k: k[2],
            )
            for key in matching_keys:
                if sira_filter is not None and key[2] not in sira_filter:
                    continue
                subs = grouped_subs.get(key, [])
                if row_filter is not None:
                    subs = [s for s in subs if row_filter(s)]
                if not subs:
                    continue
                covered_units.add(key)
                for sub in subs:
                    covered_row_ids.add(sub["row_idx"])
                    bolum = "" if sub["kategori"] == GENERIC_CATEGORY else sub["kategori"]
                    target_list.append(
                        {
                            "year": 2028,
                            "session": session,
                            "puan_turu": puan_turu,
                            "test_grubu": test_grubu,
                            "ders": app_ders,
                            "sinif": sub["sinif"],
                            "unite": f"{sub['sinif']} · {sub['tema']}",
                            "bolum": bolum,
                            "konu": sub["alt_konu"],
                            "kazanim": format_kazanim(sub, extra_prefix=extra_prefix),
                            "agirlik": "",
                        }
                    )

    # ------------------------------------------------------------------ #
    # 1) TYT Müfredatı
    # ------------------------------------------------------------------ #
    # TYT Türkçe: 9-12. sınıf 'Dil Bilgisi / Dil Yapıları' + 9. sınıf 'Edebî Kavramlar ve Tahlil'
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Türkçe Testi",
        app_ders="Türkçe",
        excel_ders="Türk Dili ve Edebiyatı",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf", "12. Sınıf"],
        row_filter=lambda s: (
            s["kategori"] == "Dil Bilgisi / Dil Yapıları"
            or (s["sinif"] == "9. Sınıf" and s["kategori"] == "Edebî Kavramlar ve Tahlil")
        ),
        extra_prefix="(TYT Türkçe Anlam & Dil Bilgisi kapsamı)",
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Temel Matematik Testi",
        app_ders="Matematik",
        excel_ders="Matematik",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Fizik",
        excel_ders="Fizik",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Kimya",
        excel_ders="Kimya",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Biyoloji",
        excel_ders="Biyoloji",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Tarih",
        excel_ders="Tarih",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Tarih",
        excel_ders="T.C. İnkılap Tarihi ve Atatürkçülük",
        grades=["12. Sınıf"],
        sira_filter={1, 2},
        extra_prefix="(TYT İnkılap Tarihi ortak kapsamı)",
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Coğrafya",
        excel_ders="Coğrafya",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Felsefe",
        excel_ders="Felsefe",
        grades=["10. Sınıf"],
    )
    add_course(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Din Kültürü",
        excel_ders="Din Kültürü ve Ahlak Bilgisi",
        grades=["9. Sınıf", "10. Sınıf"],
    )

    # ------------------------------------------------------------------ #
    # 2) AYT Müfredatı
    # ------------------------------------------------------------------ #
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SAY / EA",
        test_grubu="Matematik Testi",
        app_ders="Matematik",
        excel_ders="Matematik",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Fizik",
        excel_ders="Fizik",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Kimya",
        excel_ders="Kimya",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Biyoloji",
        excel_ders="Biyoloji",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    # AYT Edebiyat: 9-12. sınıf 'Metin Türleri' + 'Edebî Kavramlar ve Tahlil' ('Üretim Becerileri' hariç)
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 Testi",
        app_ders="Türk Dili ve Edebiyatı",
        excel_ders="Türk Dili ve Edebiyatı",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf", "12. Sınıf"],
        row_filter=lambda s: s["kategori"] in ("Metin Türleri", "Edebî Kavramlar ve Tahlil"),
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Tarih",
        excel_ders="Tarih",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf"],
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Tarih",
        excel_ders="T.C. İnkılap Tarihi ve Atatürkçülük",
        grades=["12. Sınıf"],
        sira_filter={1, 2},
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Tarih",
        excel_ders="T.C. İnkılap Tarihi ve Atatürkçülük",
        grades=["12. Sınıf"],
        sira_filter={3},
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Coğrafya",
        excel_ders="Coğrafya",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Felsefe",
        excel_ders="Felsefe",
        grades=["11. Sınıf"],
    )

    # Excel'de yer almayan seçmeli AYT Felsefe Grubu derslerini koru
    for ders_name in ("Mantık", "Psikoloji", "Sosyoloji"):
        for t in existing_topics:
            if t["session"] == "AYT" and t["ders"] == ders_name:
                item = {k: v for k, v in t.items() if k not in ("id", "sira")}
                item.setdefault("bolum", "")
                ayt_items.append(item)

    add_course(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Din Kültürü",
        excel_ders="Din Kültürü ve Ahlak Bilgisi",
        grades=["11. Sınıf", "12. Sınıf"],
    )

    # ------------------------------------------------------------------ #
    # 3) YDT Müfredatı: tamamen v2'deki resmî 9-12 TYMM İngilizce + Diğer Diller
    # ------------------------------------------------------------------ #
    add_course(
        ydt_items,
        session="YDT",
        puan_turu="DİL",
        test_grubu="Yabancı Dil Testi",
        app_ders="İngilizce",
        excel_ders="İngilizce",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf", "12. Sınıf"],
    )
    for t in existing_topics:
        if t["session"] == "YDT" and t["ders"] != "İngilizce":
            item = {k: v for k, v in t.items() if k not in ("id", "sira")}
            item.setdefault("bolum", "")
            ydt_items.append(item)

    # Doğrulama: tüm 183 tema/ünite ve Üretim Becerileri dışındaki tüm 812 alt konu kapsanmış olmalı
    missing_units = set(unit_meta.keys()) - covered_units
    if missing_units:
        raise RuntimeError(f"Excel'de işlenmeyen üniteler var ({len(missing_units)}): {sorted(missing_units)}")

    expected_rows = {
        s["row_idx"]
        for s in all_subtopics
        if not (s["ders"] == "Türk Dili ve Edebiyatı" and s["kategori"] == EXCLUDED_TDE_CATEGORY)
    }
    missing_rows = expected_rows - covered_row_ids
    if missing_rows:
        raise RuntimeError(f"Excel'de işlenmeyen alt konular var ({len(missing_rows)}): {sorted(missing_rows)[:10]}")

    # Sıra numaralarını ve benzersiz ID'leri oturum bazında yeniden ata
    final_topics: list[dict] = []
    for session_code, group_items in (
        ("TYT", tyt_items),
        ("AYT", ayt_items),
        ("YDT", ydt_items),
    ):
        for idx, item in enumerate(group_items, start=1):
            final_topics.append(
                {
                    "id": f"2028-{session_code}-{idx:03d}",
                    "year": 2028,
                    "sira": idx,
                    "session": session_code,
                    "puan_turu": item["puan_turu"],
                    "test_grubu": item["test_grubu"],
                    "ders": item["ders"],
                    "sinif": item["sinif"],
                    "unite": item["unite"],
                    "bolum": item.get("bolum", ""),
                    "konu": item["konu"],
                    "kazanim": item["kazanim"],
                    "agirlik": item.get("agirlik", ""),
                }
            )

    return final_topics


def main() -> None:
    parser = argparse.ArgumentParser(description="TYMM 2026 v2 Excel -> data/mufredat_2028.json")
    parser.add_argument("--xlsx", type=Path, default=DEFAULT_XLSX_PATH, help="Kaynak TYMM v2 Excel yolu")
    parser.add_argument("--out", type=Path, default=DEFAULT_JSON_PATH, help="Hedef JSON yolu")
    args = parser.parse_args()

    if not args.xlsx.exists():
        raise FileNotFoundError(f"Kaynak Excel bulunamadı: {args.xlsx}")

    topics = build_2028_topics(args.xlsx, args.out)
    payload = {
        "year": 2028,
        "source": "TYMM_Lise_9-12_Mufredat_Tablosu_2026_v2.xlsx (MEB / TTKB 2026 — Alt Konu Takip)",
        "total_topics": len(topics),
        "topics": topics,
    }
    args.out.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    by_sess: dict[str, int] = {}
    for t in topics:
        by_sess[t["session"]] = by_sess.get(t["session"], 0) + 1
    print(f"2028 TYMM v2 müfredatı güncellendi -> {args.out} ({len(topics)} alt konu: {by_sess})")


if __name__ == "__main__":
    main()
