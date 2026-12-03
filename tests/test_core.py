"""Müfredat ve Excel aktarım modülleri için temel testler."""

import io
from pathlib import Path
import unittest
import zipfile
import openpyxl

from curriculum import DAYS_OF_WEEK, MATRIX_SUBJECTS, CurriculumStore, map_to_matrix_subject
from excel_exporter import (
    ScheduleTask,
    export_compact_four_weeks_excel,
    export_monthly_matrix_excel,
    export_single_week_excel,
)


class TestCurriculumAndExporter(unittest.TestCase):
    def setUp(self) -> None:
        self.store = CurriculumStore()

    def test_2027_and_2028_loaded(self) -> None:
        self.assertGreater(len(self.store.get_topics(2027)), 300)
        self.assertGreater(len(self.store.get_topics(2028)), 300)

    def test_turkish_search_and_filters(self) -> None:
        # Büyük/küçük Türkçe İ/i eşleşmesi
        res = self.store.filter_topics(year=2027, session="AYT", query="trigonometri")
        self.assertTrue(any("Trigonometri" in t.unite for t in res))

        res_dil = self.store.filter_topics(year=2028, session="YDT", puan_turu="DİL")
        self.assertGreater(len(res_dil), 20)

    def test_single_week_excel_export_with_overflow(self) -> None:
        plan = {day: [] for day in DAYS_OF_WEEK}
        plan["PAZARTESİ"] = [
            ScheduleTask("TYT Matematik", f"Konu {i}", "Soru Çözümü", 25)
            for i in range(1, 10)  # 9 görev -> 6 satırlık bloku 3 satır taşırır
        ]
        plan["PAZAR"] = [
            ScheduleTask("Genel Deneme", "TYT Deneme", "Deneme", 120)
        ]

        raw = export_single_week_excel(
            plan, student_name="Zeynep Kaya", week_title="16 Şubat", shrink_empty=False
        )
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        ws = wb.active
        self.assertEqual(ws.title, "16 Şubat")
        self.assertIn("ZEYNEP KAYA", ws["A1"].value)
        self.assertEqual(ws["A1"].font.size, 10)
        self.assertEqual(ws["B3"].value, "TYT Matematik")
        self.assertEqual(ws["B11"].value, "TYT Matematik")  # 9. satır (3+8=11)
        self.assertEqual(ws["F3"].value, 25)
        self.assertEqual(ws["B43"].value, "Genel Deneme")  # 3 satır kaymış Pazar başlangıcı (40+3=43)

        raw_default = export_single_week_excel(
            plan, student_name="Halil Üzmez", week_title="1. Hafta", shrink_empty=False
        )
        ws_def = openpyxl.load_workbook(io.BytesIO(raw_default)).active
        self.assertEqual(ws_def["A1"].value, "HALİL ÜZMEZ - HAFTALIK DERS ÇALIŞMA PROGRAMI")
        self.assertEqual(ws_def.title, "Haftalık Program")

    def test_compact_four_weeks_export(self) -> None:
        w1 = {day: [] for day in DAYS_OF_WEEK}
        w1["SALI"] = [
            ScheduleTask("AYT Fizik", f"Kuvvet {i}", "Konu", 30)
            for i in range(1, 9)  # 8 görev -> 6 satırlık Salı'yı 2 satır genişletir
        ]
        w3 = {day: [] for day in DAYS_OF_WEEK}
        w3["CUMA"] = [
            ScheduleTask("TYT Türkçe", f"Paragraf {i}", "Soru Çözümü", 20)
            for i in range(1, 9)  # 3-4. Hafta'da Cuma 6 satır -> 2 satır taşar
        ]
        raw = export_compact_four_weeks_excel(
            [w1, {}, w3, {}],
            student_name="Ali Demir",
            week_labels=["16 Şub", "23 Şub", "2 Mar", "9 Mar"],
            shrink_empty=False,
        )
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        self.assertEqual(wb.sheetnames, ["1-2. Hafta Programı", "3-4. Hafta Programı"])
        ws12 = wb["1-2. Hafta Programı"]
        self.assertIn("ALİ DEMİR", ws12["A1"].value)
        self.assertEqual(ws12["A1"].font.size, 10)
        # Taban toplam satırı 47; Salı 2 satır uzadığı için 49 olmalı
        self.assertEqual(ws12["D49"].value, "=SUM(D5:D48)")
        self.assertEqual(ws12["M49"].value, "=SUM(M5:M48)")

        ws34 = wb["3-4. Hafta Programı"]
        self.assertIn("ALİ DEMİR", ws34["A1"].value)
        # 3-4. Hafta taban toplam satırı 47, Cuma 2 satır uzayınca 49 olmalı
        self.assertEqual(ws34["D49"].value, "=SUM(D5:D48)")
        self.assertEqual(ws34["M49"].value, "=SUM(M5:M48)")

    def test_shrink_empty_rows_single_and_compact(self) -> None:
        # Tek haftalık: Pazartesi 3 görev, Salı 0 görev, Çarşamba 8 görev, diğerleri 1 görev
        plan = {day: [] for day in DAYS_OF_WEEK}
        plan["PAZARTESİ"] = [
            ScheduleTask("TYT Türkçe", f"Konu {i}", "Konu", 20) for i in range(1, 4)
        ]
        plan["ÇARŞAMBA"] = [
            ScheduleTask("TYT Matematik", f"Mat {i}", "Soru Çözümü", 30) for i in range(1, 9)
        ]
        plan["PAZAR"] = [ScheduleTask("Genel Deneme", "TYT Deneme", "Deneme", 120)]

        raw_single = export_single_week_excel(
            plan, student_name="Halil Üzmez", week_title="", shrink_empty=True
        )
        ws = openpyxl.load_workbook(io.BytesIO(raw_single)).active
        # Pazartesi: 3..5 (3 satır), alt kenarlık medium olmalı
        self.assertEqual(ws["A3"].value, "PAZARTESİ")
        self.assertEqual(ws["B5"].value, "TYT Türkçe")
        self.assertEqual(ws["B5"].border.bottom.style, "medium")
        # Salı (0 görev -> 1 satır): R06
        self.assertEqual(ws["A6"].value, "SALI")
        # Çarşamba (8 görev): R07..R14
        self.assertEqual(ws["A7"].value, "ÇARŞAMBA")
        self.assertEqual(ws["B14"].value, "TYT Matematik")
        # Perşembe (0->1): R15, Cuma (0->1): R16, Cumartesi (0->1): R17, Pazar (1): R18
        self.assertEqual(ws["A18"].value, "PAZAR")
        self.assertEqual(ws["B18"].value, "Genel Deneme")
        self.assertEqual(ws["B18"].border.bottom.style, "medium")
        # Dikey gün adları sığması için tek satırlı Pazartesi/Pazar yüksekliği genişletilmiş olmalı
        self.assertGreater(ws.row_dimensions[6].height or 0, 25)
        self.assertGreater(ws.row_dimensions[18].height or 0, 30)

        # Tek haftalık daraltılmış SALI ve PERŞEMBE alt kenarlıkları medium kalmalı
        self.assertEqual(ws["B6"].border.bottom.style, "medium")
        self.assertEqual(ws["B15"].border.bottom.style, "medium")
        self.assertEqual(ws["C16"].border.bottom.style, "medium")

        # Kompakt 4 hafta: 1. hafta Pazartesi 3 görev, 2. hafta Salı 2 görev, diğer günler boş (1 satır)
        w1 = {day: [] for day in DAYS_OF_WEEK}
        w1["PAZARTESİ"] = [ScheduleTask("TYT Türkçe", f"P{i}", "Soru Çözümü", 20) for i in range(1, 4)]
        w2 = {day: [] for day in DAYS_OF_WEEK}
        w2["SALI"] = [ScheduleTask("TYT Fizik", f"F{i}", "Konu", 15) for i in range(1, 3)]
        raw_compact = export_compact_four_weeks_excel(
            [w1, w2, {}, {}], student_name="Ali Demir", shrink_empty=True
        )
        wb_c = openpyxl.load_workbook(io.BytesIO(raw_compact))
        ws12 = wb_c["1-2. Hafta Programı"]
        # Pazartesi 5..7 (3), Salı 8..9 (2), Çar..Paz 10..14 (5x1=5) -> son veri satırı 14, toplam 15
        self.assertEqual(ws12["A5"].value, "PAZARTESİ")
        self.assertEqual(ws12["A8"].value, "SALI")
        self.assertEqual(ws12["L9"].value, "F2 [Konu]")
        self.assertEqual(ws12["A14"].value, "PAZAR")
        self.assertEqual(ws12["A15"].value, "1. HAFTA TOPLAM HEDEFLENEN SORU SAYISI")
        self.assertEqual(ws12["D15"].value, "=SUM(D5:D14)")
        self.assertEqual(ws12["M15"].value, "=SUM(M5:M14)")

    def test_2028_tymm_theme_ordering_and_integrity(self) -> None:
        topics_2028 = self.store.get_topics(2028)
        self.assertEqual(len(topics_2028), 860)

        # Her ders içinde üniteler ve ünite içi alt bölümler bitişik sırada olmalı
        by_sd: dict[tuple[str, str], list] = {}
        for t in topics_2028:
            by_sd.setdefault((t.session, t.ders), []).append(t)

        for (sess, ders), items in by_sd.items():
            seen_units: set[str] = set()
            prev_unit = None
            seen_bolums: set[str] = set()
            prev_bolum = None
            for t in items:
                if t.unite != prev_unit:
                    self.assertNotIn(
                        t.unite,
                        seen_units,
                        f"Bitişik olmayan/birleşen ünite: {sess} · {ders} -> {t.unite}",
                    )
                    seen_units.add(t.unite)
                    prev_unit = t.unite
                    seen_bolums = set()
                    prev_bolum = None
                if t.bolum != prev_bolum:
                    self.assertNotIn(
                        t.bolum,
                        seen_bolums,
                        f"Bitişik olmayan alt bölüm: {sess} · {ders} / {t.unite} -> {t.bolum}",
                    )
                    seen_bolums.add(t.bolum)
                    prev_bolum = t.bolum

        # Matematik ve Geometri tek "Matematik" altında birleşmiş ve atlamasız olmalı
        self.assertNotIn("Geometri", self.store.get_subjects(2028, session="TYT"))
        self.assertNotIn("Geometri", self.store.get_subjects(2028, session="AYT"))

        tyt_mat = self.store.filter_topics(2028, session="TYT", ders="Matematik")
        self.assertEqual(len(tyt_mat), 41)
        tyt_mat_units = list(
            self.store.group_by_subject_and_unit(tyt_mat)["TYT · Matematik"].keys()
        )
        self.assertEqual(
            tyt_mat_units,
            [
                "9. Sınıf · 1. Tema: Sayılar",
                "9. Sınıf · 2. Tema: Nicelikler ve Değişimler",
                "9. Sınıf · 3. Tema: Geometrik Şekiller",
                "9. Sınıf · 4. Tema: Eşlik ve Benzerlik",
                "9. Sınıf · 5. Tema: Algoritma ve Bilişim",
                "9. Sınıf · 6. Tema: İstatistiksel Araştırma Süreci",
                "9. Sınıf · 7. Tema: Veriden Olasılığa",
                "10. Sınıf · 1. Tema: Geometrik Şekiller",
                "10. Sınıf · 2. Tema: İstatistiksel Araştırma Süreci",
                "10. Sınıf · 3. Tema: Sayılar",
                "10. Sınıf · 4. Tema: Nicelikler ve Değişimler",
                "10. Sınıf · 5. Tema: Sayma, Algoritma ve Bilişim",
                "10. Sınıf · 6. Tema: Analitik İnceleme",
                "10. Sınıf · 7. Tema: Veriden Olasılığa",
            ],
        )

        ayt_mat = self.store.filter_topics(2028, session="AYT", ders="Matematik")
        self.assertEqual(len(ayt_mat), 36)
        ayt_mat_units = list(
            self.store.group_by_subject_and_unit(ayt_mat)["AYT · Matematik"].keys()
        )
        self.assertEqual(
            ayt_mat_units,
            [
                "11. Sınıf · 1. Tema: İstatistiksel Araştırma Süreci",
                "11. Sınıf · 2. Tema: Geometrik Şekiller",
                "11. Sınıf · 3. Tema: Nicelikler ve Değişimler (1)",
                "11. Sınıf · 3. Tema: Nicelikler ve Değişimler (2)",
                "11. Sınıf · 3. Tema: Nicelikler ve Değişimler (3)",
                "12. Sınıf · 1. Tema: Nicelikler ve Değişimler (1)",
                "12. Sınıf · 1. Tema: Nicelikler ve Değişimler (2)",
                "12. Sınıf · 2. Tema: Geometrik Şekiller",
                "12. Sınıf · 3. Tema: Geometrik Cisimler",
                "12. Sınıf · 4. Tema: Değişimin Matematiği (1)",
                "12. Sınıf · 4. Tema: Değişimin Matematiği (2)",
                "12. Sınıf · 4. Tema: Değişimin Matematiği (3)",
                "12. Sınıf · 5. Tema: Hazır Veriler Üzerinde Çalışma",
            ],
        )
        # Resmî 2026 TYMM 12. sınıf programında İntegral yer almaz
        self.assertFalse(any("integral" in t.konu.lower() for t in ayt_mat))

        # AYT Coğrafya'da 11. ve 12. sınıf 1..7 sırasıyla ve ayrı olmalı
        ayt_cog_units = list(
            self.store.group_by_subject_and_unit(
                self.store.filter_topics(2028, session="AYT", ders="Coğrafya")
            )["AYT · Coğrafya"].keys()
        )
        self.assertEqual(len(ayt_cog_units), 14)
        self.assertTrue(ayt_cog_units[5].startswith("11. Sınıf · 6. Ünite:"))
        self.assertTrue(ayt_cog_units[6].startswith("11. Sınıf · 7. Ünite:"))
        self.assertTrue(ayt_cog_units[12].startswith("12. Sınıf · 6. Ünite:"))
        self.assertTrue(ayt_cog_units[13].startswith("12. Sınıf · 7. Ünite:"))

        # Kimya ve Biyoloji'de anlamlı alt bölümler ('bolum') dolu olmalı ve arama desteklemeli
        tyt_kimya = self.store.filter_topics(2028, session="TYT", ders="Kimya")
        self.assertEqual(len(tyt_kimya), 41)
        self.assertIn("Atomdan Periyodik Tabloya", {t.bolum for t in tyt_kimya})
        self.assertIn("Gazlar", {t.bolum for t in tyt_kimya})
        self.assertGreater(
            len(self.store.filter_topics(2028, session="TYT", ders="Kimya", query="gazlar")),
            0,
        )
        # "İçerik Çerçevesi" yazan derslerde bolum boş olmalı
        self.assertTrue(all(t.bolum == "" for t in tyt_mat))

        # TDE / TYT Türkçe: Üretim Becerileri hariç, 9-12 dil/anlam ve edebiyat eksiksiz
        tyt_tr = self.store.filter_topics(2028, session="TYT", ders="Türkçe")
        ayt_tde = self.store.filter_topics(2028, session="AYT", ders="Türk Dili ve Edebiyatı")
        self.assertEqual(len(tyt_tr), 20)
        self.assertEqual(len(ayt_tde), 48)
        self.assertFalse(any(t.bolum == "Üretim Becerileri" for t in tyt_tr + ayt_tde))

        # YDT İngilizce tamamen v2'deki 9-12 TYMM İngilizce (30 tema, 157 alt konu) olmalı
        ydt_en = self.store.filter_topics(2028, session="YDT", ders="İngilizce")
        self.assertEqual(len(ydt_en), 157)
        ydt_en_units = list(
            self.store.group_by_subject_and_unit(ydt_en)["YDT · İngilizce"].keys()
        )
        self.assertEqual(len(ydt_en_units), 30)
        self.assertEqual(ydt_en_units[0], "9. Sınıf · Theme 1: School Life (B1.1)")
        self.assertEqual(ydt_en_units[-1], "12. Sınıf · Theme 6: Life in the Universe & Future (B1.4)")
        self.assertEqual(
            {t.bolum for t in ydt_en},
            {"Tema Alt Başlığı (Sub-theme)", "Dil Bilgisi (Grammar)"},
        )

    def test_monthly_matrix_export_and_mapping(self) -> None:
        self.assertEqual(map_to_matrix_subject("TYT", "Matematik"), "TEMEL MATEMATİK")
        self.assertEqual(map_to_matrix_subject("TYT", "Matematik", "TYT GEOMETRİ"), "TYT GEOMETRİ")
        self.assertEqual(map_to_matrix_subject("AYT", "Matematik", "AYT GEOMETRİ"), "AYT GEOMETRİ")
        self.assertEqual(map_to_matrix_subject("AYT", "Tarih", "AYT TARİH 2"), "AYT TARİH 2")
        self.assertEqual(map_to_matrix_subject("AYT", "Tarih", None, "SÖZ"), "AYT TARİH 2")
        self.assertEqual(map_to_matrix_subject("AYT", "Tarih", None, "EA / SÖZ"), "AYT TARİH 1")
        self.assertIsNone(map_to_matrix_subject("YDT", "İngilizce"))
        self.assertIsNone(map_to_matrix_subject("YDT", "İngilizce", "TÜRKÇE"))
        self.assertIsNone(map_to_matrix_subject("Genel", "Deneme", "TÜRKÇE"))
        self.assertEqual(len(MATRIX_SUBJECTS), 22)

        matrix_weeks = [
            {
                "TÜRKÇE": {
                    "topics": ["Sözcükte Anlam", "Cümlede Anlam", "Paragraf Taktikleri"],
                    "target_questions": 180,
                },
                "AYT MATEMATİK": {
                    "topics": ["Türev", "İntegral"],
                    "target_questions": 120,
                },
            },
            {
                "TÜRKÇE": {"topics": ["Ses Bilgisi"], "target_questions": 100},
            },
            {},
            {},
        ]
        raw = export_monthly_matrix_excel(
            matrix_weeks=matrix_weeks,
            student_name="Elif Yılmaz",
            week_labels=["16 Şub", "23 Şub", "2 Mar", "9 Mar"],
        )
        wb = openpyxl.load_workbook(io.BytesIO(raw))
        ws = wb.active
        self.assertIn("ELİF YILMAZ", ws["A1"].value)
        self.assertEqual(ws["B2"].value, "1. HAFTA (16 Şub)")
        self.assertEqual(ws["B3"].value, "Sözcükte Anlam\nCümlede Anlam\nParagraf Taktikleri")
        self.assertEqual(ws["C3"].value, 180)
        self.assertEqual(ws["D3"].value, "Ses Bilgisi")
        self.assertEqual(ws["E3"].value, 100)
        self.assertEqual(ws["J3"].value, '=IF(SUM(C3,E3,G3,I3)>0,SUM(C3,E3,G3,I3),"")')
        self.assertEqual(ws["B13"].value, "Türev\nİntegral")
        self.assertEqual(ws["C13"].value, 120)
        self.assertEqual(ws["C25"].value, '=IF(SUM(C3:C24)>0,SUM(C3:C24),"")')
        self.assertEqual(ws["J25"].value, '=IF(SUM(J3:J24)>0,SUM(J3:J24),"")')
        self.assertGreater(ws.row_dimensions[3].height or 0, 19.5)

    def test_fastapi_endpoints_and_export(self) -> None:
        import app as web_app

        html_resp = web_app.index()
        self.assertEqual(html_resp.status_code, 200)
        self.assertIn(b"YKS Program Planlay", html_resp.body)

        curr_py_resp = web_app.get_curriculum_py()
        self.assertTrue(Path(curr_py_resp.path).is_file())
        exp_py_resp = web_app.get_excel_exporter_py()
        self.assertTrue(Path(exp_py_resp.path).is_file())
        mounted_names = {getattr(r, "name", None) for r in web_app.app.routes}
        self.assertIn("data", mounted_names)
        self.assertIn("templates", mounted_names)

        meta = web_app.get_meta()
        self.assertEqual(meta["years"], [2027, 2028])

        subjs = web_app.get_subjects(year=2027, session="TYT", puan_turu="Tümü")
        self.assertGreater(subjs["total"], 100)

        curr = web_app.get_curriculum(year=2028, session="AYT", puan_turu="SAY", ders="Matematik", q="türev")
        self.assertGreater(curr["total"], 0)

        for mode in ("single", "compact", "monthly"):
            payload = web_app.ExportPayload(
                student_name="Test Öğrenci",
                template_mode=mode,
                week_labels=["16 Şubat", "23 Şubat", "2 Mart", "9 Mart"],
                weeks=[{"PAZARTESİ": [web_app.TaskPayload(ders="TYT Türkçe", konu="Paragraf", target_questions=20)]}],
                monthly_matrix=[{"TÜRKÇE": web_app.MatrixEntryPayload(topics=["Paragraf"], target_questions=100)}],
                shrink_empty=True,
            )
            resp = web_app.export_excel(payload)
            self.assertEqual(resp.status_code, 200)
            self.assertIn("Content-Disposition", resp.headers)
            wb = openpyxl.load_workbook(io.BytesIO(resp.body))
            self.assertGreaterEqual(len(wb.sheetnames), 1)


if __name__ == "__main__":
    unittest.main()
