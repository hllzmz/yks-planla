"""TYMM_Lise_9-12_Mufredat_Tablosu_2026.xlsx dosyasından 2028 YKS müfredatını üretir.

Kaynak Excel'deki 153 resmî tema/ünite satırını sınıf ve resmî tema sırasını
hiç bozmadan (atlamasız ve sınıf çakışmasız) data/mufredat_2028.json dosyasına
dönüştürür; Excel'de yer almayan YDT ve seçmeli AYT Felsefe Grubu (Mantık,
Psikoloji, Sosyoloji) konularını mevcut 2028 verisinden korur.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_JSON_PATH = ROOT / "data" / "mufredat_2028.json"
DEFAULT_XLSX_PATH = Path("/tmp/TYMM_Lise_9-12_Mufredat_Tablosu_2026.xlsx")


def clean_str(val) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split())


# --------------------------------------------------------------------------- #
# Resmî Excel satırlarının (Sınıf, Ders, Sıra) -> çalışılabilir alt konu
# başlıklarına ayrımı. Her liste maddesi ilgili Excel satırındaki "Resmî Konu
# Başlıkları (İçerik Çerçevesi)" metnine birebir sadıktır.
# --------------------------------------------------------------------------- #

# TYT Türkçe: 9-11. sınıf TDE temalarındaki anlam ve dil bilgisi alt başlıkları
TYT_TURKCE_SPLITS: dict[tuple[str, int], list[str]] = {
    ("9. Sınıf", 1): [
        "Sözcükte Anlam, Edebî Dil – Günlük Dil, İmge ve Sembol",
        "Söz Sanatları",
        "Ses Bilgisi (Ünlü ve Ünsüz Olayları)",
        "Yazım Kuralları ve Noktalama İşaretleri",
    ],
    ("9. Sınıf", 2): [
        "Cümlede Anlam ve Ses Özellikleri",
        "Paragrafta Konu, Tema ve Ana Duygu / Ana Düşünce",
        "Paragrafta Yardımcı Düşünceler ve Çıkarım",
    ],
    ("9. Sınıf", 3): [
        "Paragrafta Yapı Unsurları ve Akış",
        "Kelime Düzeyinde Şekil Bilgisi (Kök, Ekler ve Sözcük Yapısı)",
    ],
    ("9. Sınıf", 4): [
        "Üslup, Anlatım Biçimleri ve Anlatım Teknikleri",
        "Cümle Düzeyinde Şekil Bilgisi ve Anlatım Bozuklukları",
    ],
    ("10. Sınıf", 1): [
        "İsimler (Adlar), Sıfatlar (Ön Adlar) ve Tamlamalar",
    ],
    ("10. Sınıf", 2): [
        "Zamirler (Adıllar), Edat, Bağlaç ve Ünlem",
    ],
    ("10. Sınıf", 3): [
        "Zarflar (Belirteçler)",
    ],
    ("10. Sınıf", 4): [
        "Fiiller (Eylemler) ve Ek Fiil",
    ],
    ("11. Sınıf", 1): [
        "Fiilimsiler (Eylemsiler)",
    ],
    ("11. Sınıf", 2): [
        "Fiilde Kip ve Çatı",
    ],
    ("11. Sınıf", 3): [
        "Cümlenin Ögeleri",
    ],
    ("11. Sınıf", 4): [
        "Cümle Türleri",
    ],
}

# AYT Türk Dili ve Edebiyatı: 9-12. sınıf 16 resmî tema
AYT_TDE_SPLITS: dict[tuple[str, int], list[str]] = {
    ("9. Sınıf", 1): [
        "Şiir, Deneme ve Mülakat",
        "Edebî Dil – Günlük Dil, İmge, Sembol ve Söz Sanatları",
    ],
    ("9. Sınıf", 2): [
        "Hikâye, Anı ve İstiklal Marşı (Şiir); Konu, Tema ve Ana Duygu",
    ],
    ("9. Sınıf", 3): [
        "Hikâye, Gezi Yazısı, Eski Anadolu Türkçesi Şiir (Yunus Emre) ve Belgesel; Yapı Unsurları",
    ],
    ("9. Sınıf", 4): [
        "Roman, Eleştiri, Tiyatro ve Otobiyografi; Üslup ve Anlatım Teknikleri",
    ],
    ("10. Sınıf", 1): [
        "Sözlü Gelenek ve Halk Şiiri: Koşuk, Türkü, Koşma, Ninni (Sagu, Destan, Sav) ve Masal",
    ],
    ("10. Sınıf", 2): [
        "Gazel, Kaside, Şarkı ve Aruz-Ritim Geleneği",
        "Cumhuriyet Dönemi Saf Şiir ve Söyleşi",
    ],
    ("10. Sınıf", 3): [
        "Doğal ve Yapma Destanlar, Motif ve Tahkiye Geleneği",
        "Mesnevi, Halk Hikâyesi ve Fabl",
    ],
    ("10. Sınıf", 4): [
        "Dede Korkut Hikâyeleri",
        "Tanzimat Şiiri, Servetifünun Romanı, Fecriati Şiiri ve Millî Edebiyat Hikâyesi",
    ],
    ("11. Sınıf", 1): [
        "Geleneksel Türk Tiyatrosu (Karagöz)",
        "Mektup, Dilekçe, İletişim ve E-Posta",
    ],
    ("11. Sınıf", 2): [
        "Orhun Abideleri, Dîvânu Lugâti't-Türk ve Kutadgu Bilig",
        "Türk Dünyası Hikâyesi, Anı ve Âşık Atışmaları",
    ],
    ("11. Sınıf", 3): [
        "Roman, Biyografi, Tezkire ve Radyo Tiyatrosu",
    ],
    ("11. Sınıf", 4): [
        "Modern Tiyatro, Küçürek Hikâye ve Öğretici Belgesel",
    ],
    ("12. Sınıf", 1): [
        "Günlük, Şiir, Blog Yazısı, Hikâye ve Kişisel Gelişim Söyleşisi",
    ],
    ("12. Sınıf", 2): [
        "Roman, Makale (Temel Hak ve Özgürlükler), Eleştiri ve 5N1K Haber Metni",
    ],
    ("12. Sınıf", 3): [
        "Gezi Yazısı, Hikâye (Çevre ve Sürdürülebilirlik), Broşür ve Teknoloji-Çevre Haber Metni",
    ],
    ("12. Sınıf", 4): [
        "Makale, Hikâye (Meslek Seçimi ve Gelecek), Öz Geçmiş ve Mülakat",
    ],
}

# Diğer tüm resmî dersler: (Sınıf, Excel Ders Adı, Sıra) -> [alt konular]
OFFICIAL_SPLITS: dict[tuple[str, str, int], list[str]] = {
    # ---------------- MATEMATİK (9-10 TYT, 11-12 AYT) ---------------- #
    ("9. Sınıf", "Matematik", 1): [
        "Gerçek Sayıların Üslü ve Köklü Gösterimleri",
        "Gerçek Sayı Aralıkları ve Küme Sembolleri",
        "Sayı Kümeleri ve İşlem Özellikleri",
    ],
    ("9. Sınıf", "Matematik", 2): [
        "Doğrusal Fonksiyonlar ve Nitel Özellikleri",
        "Mutlak Değer Fonksiyonu",
        "Doğrusal Fonksiyonlarla Denklem ve Eşitsizlik Problemleri",
    ],
    ("9. Sınıf", "Matematik", 3): [
        "Üçgende Açı ve Kenarla İlgili Özellikler ve İlişkiler",
    ],
    ("9. Sınıf", "Matematik", 4): [
        "Geometrik Dönüşümler",
        "Eşlik ve Benzerlik Koşulları ile Benzer Üçgenler",
        "Tales, Öklid ve Pisagor Teoremleri",
        "Eşlik ve Benzerlik Problemleri",
    ],
    ("9. Sınıf", "Matematik", 5): [
        "Algoritma Temelli Problemler",
        "Mantık Bağlaçları, Niceleyiciler ve Algoritmik Problemlerde Kullanımı",
    ],
    ("9. Sınıf", "Matematik", 6): [
        "Tek Nicel Değişkenli Veri Dağılımları",
        "Başkaları Tarafından Oluşturulan Veri Dağılımlarını İnceleme",
    ],
    ("9. Sınıf", "Matematik", 7): [
        "Deneysel Olasılık ve Teorik Olasılık",
    ],
    ("10. Sınıf", "Matematik", 1): [
        "Dik Üçgende Trigonometrik Oranlar ve Özdeşlikler",
        "Üçgende Yardımcı Elemanlar",
        "Üçgenin Alanı",
        "Sinüs ve Kosinüs Teoremleri",
    ],
    ("10. Sınıf", "Matematik", 2): [
        "İki Kategorik Değişkenli Veriler",
        "Başkaları Tarafından Oluşturulan İki Kategorik Değişkenli Verileri İnceleme",
    ],
    ("10. Sınıf", "Matematik", 3): [
        "Bir Doğal Sayının Asal Çarpanları ve Bölenleri",
        "EBOB ve EKOK",
        "Bölünebilme Kuralları",
    ],
    ("10. Sınıf", "Matematik", 4): [
        "Fonksiyon Olma Şartları",
        "Karesel Fonksiyonlar (Parabol)",
        "Karekök ve Rasyonel Fonksiyonlar",
        "Ters Fonksiyonlar",
        "İkinci Dereceden Denklem ve Eşitsizlik Problemleri",
    ],
    ("10. Sınıf", "Matematik", 5): [
        "Sayma Stratejileri",
        "Cebirsel ve Fonksiyonel İşlemlerin Algoritmik Yapısı",
    ],
    ("10. Sınıf", "Matematik", 6): [
        "Dik Koordinat Sisteminde Noktanın Analitik İncelenmesi",
        "Dik Koordinat Sisteminde Doğrunun Analitik İncelenmesi",
    ],
    ("10. Sınıf", "Matematik", 7): [
        "Koşullu Olasılık ve Bayes Teoremi",
    ],
    ("11. Sınıf", "Matematik", 1): [
        "İki Nicel Değişkenli Veriler",
        "Başkaları Tarafından Oluşturulan İki Nicel Değişkenli Verileri İnceleme",
    ],
    ("11. Sınıf", "Matematik", 2): [
        "Çokgenlerin Sınıflandırılması, Dışbükey Çokgenler ve Problemleri",
        "Dörtgenlerin Özellikleri ve Özel Dörtgenler Arasındaki İlişkiler",
    ],
    ("11. Sınıf", "Matematik", 3): [
        "Trigonometrik Fonksiyonlar ve Nitel Özellikleri",
        "Trigonometrik Denklemler İçeren Problemler",
    ],
    ("11. Sınıf", "Matematik", 4): [
        "Üstel Fonksiyonlar ve Tersleri",
        "Logaritmik Fonksiyonlar",
        "Üstel ve Logaritmik Denklem-Eşitsizlik Problemleri",
    ],
    ("11. Sınıf", "Matematik", 5): [
        "Fonksiyonlarda Dört İşlem",
        "Fonksiyonların Bileşkesi",
    ],
    ("12. Sınıf", "Matematik", 1): [
        "Gerçek Sayı Dizileri",
        "Aritmetik ve Geometrik Diziler",
    ],
    ("12. Sınıf", "Matematik", 2): [
        "Polinom Fonksiyonlar ve Nitel Özellikleri",
        "Polinom ve Rasyonel Denklem-Eşitsizlik Problemleri",
    ],
    ("12. Sınıf", "Matematik", 3): [
        "Çemberin Elemanları ve Çemberde Açı Özellikleri",
        "Çemberde Kiriş ve Teğet Özellikleri",
        "Çember ve Daire Problemleri",
    ],
    ("12. Sınıf", "Matematik", 4): [
        "Dik Prizma ve Dik Dairesel Silindir",
        "Dik Piramit, Dik Dairesel Koni ve Küre",
    ],
    ("12. Sınıf", "Matematik", 5): [
        "Grafik ve Cebirsel Temsilli Fonksiyonların Limiti ve Belirsizlik Durumları",
        "Fonksiyonların Sürekliliği",
    ],
    ("12. Sınıf", "Matematik", 6): [
        "Fonksiyonların Türevi ve Türevinin Olmadığı Noktalar",
        "Fonksiyonel İşlemlerin Türevi",
    ],
    ("12. Sınıf", "Matematik", 7): [
        "Türevin Geometrik Yorumu",
        "Türev Uygulamaları",
    ],
    ("12. Sınıf", "Matematik", 8): [
        "Toplumsal ve Bilimsel Durumlara İlişkin Hazır Veriler",
    ],
    # ---------------- FİZİK (9-10 TYT, 11-12 AYT) ---------------- #
    ("9. Sınıf", "Fizik", 1): [
        "Fizik Bilimi, Alt Dalları, Fizik Bilimine Yön Verenler ve Kariyer Keşfi",
    ],
    ("9. Sınıf", "Fizik", 2): [
        "Temel ve Türetilmiş Nicelikler, Skaler ve Vektörel Nicelikler",
        "Vektörler",
        "Doğadaki Temel Kuvvetler",
        "Hareket ve Hareket Türleri",
    ],
    ("9. Sınıf", "Fizik", 3): [
        "Basınç, Sıvılarda Basınç ve Açık Hava Basıncı",
        "Kaldırma Kuvveti",
        "Bernoulli İlkesi",
    ],
    ("9. Sınıf", "Fizik", 4): [
        "İç Enerji, Isı ve Sıcaklık İlişkisi, Öz Isı ve Isı Sığası",
        "Hâl Değişimi ve Isıl Denge",
        "Isı Aktarım Yolları ve Isı İletim Hızı",
    ],
    ("10. Sınıf", "Fizik", 1): [
        "Sabit Hızlı Hareket",
        "Bir Boyutta Sabit İvmeli Hareket",
    ],
    ("10. Sınıf", "Fizik", 2): [
        "İş, Enerji ve Güç",
        "Enerji Biçimleri, Mekanik Enerji ve Enerji Kaynakları",
    ],
    ("10. Sınıf", "Fizik", 3): [
        "Basit Elektrik Devreleri, Elektrik Akımı ve Ohm Yasası",
        "Dirençlerin ve Üreteçlerin Bağlanması",
        "Elektrik Güvenliği ve Topraklama",
    ],
    ("10. Sınıf", "Fizik", 4): [
        "Periyodik Hareketler, Dalgaların Temel Kavramları, Sınıflandırılması ve Yayılma Sürati",
        "Su Dalgalarında Yansıma ve Kırılma",
        "Rezonans ve Deprem",
    ],
    ("11. Sınıf", "Fizik", 1): [
        "Serbest Düşme ve İki Boyutta Sabit İvmeli Hareket",
        "Newton Hareket Yasaları, Sürtünme Kuvveti ve Limit Hız",
        "Çembersel Hareket",
    ],
    ("11. Sınıf", "Fizik", 2): [
        "Elektriksel Kuvvet ve Elektriksel Alan",
        "Manyetik Alan ve Manyetik Kuvvet",
        "İndüksiyon Akımı ve Transformatörler",
    ],
    ("11. Sınıf", "Fizik", 3): [
        "Işık Şiddeti, Işık Akısı ve Aydınlanma",
        "Düzlem ve Küresel Aynalar",
        "Işığın Kırılması, Görünür Derinlik, Fiber Optik ve Prizmalar",
        "Mercekler",
    ],
    ("12. Sınıf", "Fizik", 1): [
        "Tork ve Denge",
        "İtme (İmpuls), Momentum ve Momentumun Korunumu",
        "Eylemsizlik Momenti ve Açısal Momentum",
    ],
    ("12. Sınıf", "Fizik", 2): [
        "Yay Sabiti ve Yayın Esneklik Potansiyel Enerjisi",
        "Sürtünme Kuvvetinin Yaptığı İş, Enerjinin Korunumu ve Verim",
    ],
    ("12. Sınıf", "Fizik", 3): [
        "Su Dalgalarında ve Işıkta Kırınım ve Girişim",
        "Elektromanyetik Dalgalar, Işık Renkleri ve Dalga Cihazları",
    ],
    ("12. Sınıf", "Fizik", 4): [
        "Siyah Cisim Işıması ve Fotoelektrik Etki",
        "Yarı İletkenlik ve Süper İletkenlik",
        "Standart Model, Modern Atom Teorisi ve Nükleer Enerji",
    ],
    # ---------------- KİMYA (9-10 TYT, 11-12 AYT) ---------------- #
    ("9. Sınıf", "Kimya", 1): [
        "Günlük Hayatta Kimya, Kimyasal Maddelerin Kullanımı, Güvenlik ve Alt Disiplinler",
        "Bohr ve Modern Atom Teorisi, Atom Orbitalleri ve Elektron Dizilimi",
        "Periyodik Tabloda Yer Bulma ve Periyodik Özellikler",
    ],
    ("9. Sınıf", "Kimya", 2): [
        "Metalik, İyonik ve Kovalent Bağ, Lewis Nokta Yapısı, Polarlık ve Adlandırma",
        "Moleküller Arası Etkileşimler",
        "Katılar (Amorf ve Kristal) ve Sıvılar (Buhar Basıncı, Kaynama Sıcaklığı, Viskozite, Yüzey Gerilimi)",
    ],
    ("9. Sınıf", "Kimya", 3): [
        "Metal Nanoparçacıklar, Çevresel Etkileri ve Yeşil Kimyanın Atık Önleme İlkesi",
    ],
    ("10. Sınıf", "Kimya", 1): [
        "Kimyasal Değişimin Göstergeleri, Tepkime Oluşumu ve Türleri",
        "Mol Kavramı, Denklem Denkleştirme ve Stokiyometrik Hesaplamalar",
        "Gazların Özellikleri, Kinetik Moleküler Teori ve Gaz Yasaları",
        "İdeal Gaz Yasası ve Graham Difüzyon-Efüzyon Yasası",
    ],
    ("10. Sınıf", "Kimya", 2): [
        "Çözünme Süreci, Çözünebilirlik ve Çözünürlüğe Etki Eden Faktörler",
        "Çözeltilerin Sınıflandırılması ve Derişim Birimleri (Molarite ve ppm)",
        "Koligatif Özellikler (Kaynama Noktası Yükselmesi, Donma Noktası Düşmesi)",
    ],
    ("10. Sınıf", "Kimya", 3): [
        "Yeşil Kimya, Makro-Mikro Ölçekli Deneyler ve Atmosferdeki Tepkimeler / Küresel Sorunlar",
    ],
    ("11. Sınıf", "Kimya", 1): [
        "Fiziksel ve Kimyasal Olaylarda Enerji Değişimi, Bağ Enerjileri ve Tepkime Entalpileri",
        "Çarpışma Teorisi, Tepkime Hızı, Hıza Etki Eden Faktörler ve Hız Denklemi",
    ],
    ("11. Sınıf", "Kimya", 2): [
        "Tersinir Tepkimeler, Kimyasal Denge, Denge Sabiti ve Tepkime Oranı",
        "Dengeye Etki Eden Faktörler (Le Chatelier İlkesi)",
        "Suyun Otoiyonizasyonu, Asit-Baz Teorileri, pH Hesaplamaları, Nötralleşme ve Titrasyon",
        "Çözünürlük Dengesi (Kçç)",
    ],
    ("11. Sınıf", "Kimya", 3): [
        "Yeşil Hidrojen Enerjisi, Nanoteknolojik Ürünler ile Mikroplastik ve Nanoplastiklerin Etkileri",
    ],
    ("12. Sınıf", "Kimya", 1): [
        "Redoks Tepkimeleri, Yarı Tepkimeler ve Metalik Aktiflik",
        "Galvanik Hücreler, Standart Hidrojen Elektrot, İndirgenme Potansiyeli ve Hücre Potansiyeli",
        "Elektrolitik Hücreler, Faraday Yasaları, Elektrolizle Kaplama ve Korozyon",
    ],
    ("12. Sınıf", "Kimya", 2): [
        "Sigma ve Pi Bağları, Hibritleşme, Molekül Geometrisi ve VSEPR Kuramı",
        "Organik Bileşik Formülleri, Alifatik ve Aromatik Hidrokarbonlar, Adlandırma ve İzomerlik",
        "Fonksiyonel Gruplar (Alkol, Eter, Aldehit, Keton, Karboksilik Asit, Ester) ve Karbon Temelli Enerji Kaynakları",
    ],
    ("12. Sınıf", "Kimya", 3): [
        "Nanobilim, Yeşil Kimya, Boyaya Duyarlı Güneş Pili, Biyobozunur Polimer ve Yapay Zekâ",
    ],
    # ---------------- BİYOLOJİ (9-10 TYT, 11-12 AYT) ---------------- #
    ("9. Sınıf", "Biyoloji", 1): [
        "Biyolojinin Önemi, Bilimin Doğası, Bilimsel Araştırma Süreçleri, Bilim Etiği ve Canlıların Ortak Özellikleri",
        "İnorganik Moleküller (Su ve Mineraller)",
        "Organik Moleküller (Karbohidrat, Lipit, Protein, Enzimler, Nükleik Asitler, Vitaminler)",
    ],
    ("9. Sınıf", "Biyoloji", 2): [
        "Prokaryot ve Ökaryot Hücre, Hücre Zarı, Sitoplazma, Organeller ve Çekirdek",
        "Hücre Zarından Madde Geçişleri",
        "Modern Sınıflandırma, Üç Üst Âlem (Domain) Sistemi ve Biyoçeşitlilik",
    ],
    ("10. Sınıf", "Biyoloji", 1): [
        "Canlılık İçin Enerjinin Önemi (ATP), Fotosentez ve Kemosentez",
        "Hücre İçi/Dışı Sindirim, Canlılarda Sindirim Yapıları ve İnsanda Sindirim-Emilim-Taşıma",
        "Hücresel Solunum (Glikoliz, Sitrik Asit Döngüsü, ETS), Fermantasyon ve Enerji-Metabolizma İlişkisi",
    ],
    ("10. Sınıf", "Biyoloji", 2): [
        "Ekosistemin Bileşenleri, Tür İçi ve Türler Arası Etkileşimler, Süksesyon ve Popülasyon Dinamikleri",
        "Madde ve Enerji Akışı, Besin Ağları, Biyolojik Birikim ve Madde Döngüleri (Su, Karbon, Azot)",
        "Ekolojik Sürdürülebilirlik, Ekolojik Ayak İzi ve Atık Yönetimi",
    ],
    ("11. Sınıf", "Biyoloji", 1): [
        "Bitkisel Hormonlar, Tropizma ve Nasti",
        "Reseptörler, Nöronlar, Sinyal İletimi, Sinaps, Duyu Organları, Sinir Sistemi ve Refleksler",
        "Kemik, Eklem, Kas ve Kas Kasılma Mekanizması",
        "Doğal ve Kazanılmış Bağışıklık ile Alerji",
    ],
    ("11. Sınıf", "Biyoloji", 2): [
        "Homeostatik Yapı ve Süreçler ile Pozitif ve Negatif Geri Bildirim",
        "Sinir, Endokrin, Dolaşım, Solunum ve Boşaltım Sistemlerinin Eş Güdümlü Çalışması",
        "Homeostazi Bozuklukları (Diyabet, Tansiyon, Obezite)",
    ],
    ("12. Sınıf", "Biyoloji", 1): [
        "Hücre Bölünmesi, Kromozom Yapısı ve Hücre Döngüsü (İnterfaz, Mitoz, Sitokinez, Mayoz, Ayrılmama)",
        "Eşeysiz ve Eşeyli Üreme (Gametogenez ve Döllenme)",
        "İnsanda Üreme ve Embriyonik Gelişim",
        "Çiçekli Bitkilerde Üreme ve Çimlenme",
    ],
    ("12. Sınıf", "Biyoloji", 2): [
        "Nükleik Asitler, DNA Replikasyonu ve Gen İfadesi (Genetik Kod, Transkripsiyon, Translasyon)",
        "Kalıtım (Mendel İlkeleri, Eş Baskınlık, Çok Alellilik, Eşeye Bağlı Kalıtım, Soyağacı)",
        "Biyoteknoloji Uygulamaları ve Etik",
    ],
    # ---------------- TARİH & İNKILAP TARİHİ ---------------- #
    ("9. Sınıf", "Tarih", 1): [
        "Tarih Öğrenmenin Faydaları, Tarihin Doğası, Tarihsel Bilginin Üretim Süreci ve Dijitalleşme",
    ],
    ("9. Sınıf", "Tarih", 2): [
        "Tarım Devrimi ve Eski Çağ Medeniyetlerinde Yönetim, Ordu, Hukuk, İnanç, Bilim ve Sanat",
        "Türklerde Konargöçer Yaşam",
    ],
    ("9. Sınıf", "Tarih", 3): [
        "Orta Çağ'da Kitlesel Göçler, Başlıca Devletlerin Yönetim-Ordu Yapıları ve Ticaret Yolları",
        "Orta Çağ Medeniyet Havzalarında Bilim, Kültür ve Sanat",
    ],
    ("10. Sınıf", "Tarih", 1): [
        "Önemli Askerî Mücadeleler ile Türk Devlet ve Ordu Teşkilatında Değişim (1040-1299)",
        "Sosyal Yaşam, Ekonomik Faaliyetler ve Türk-İslam Medeniyetinin Etkileri",
    ],
    ("10. Sınıf", "Tarih", 2): [
        "Osmanlı'nın Kuruluşuna Dair Görüşler ile Anadolu ve Rumeli Mücadeleleri",
        "Osmanlı'da Ordu, Hukuk, Toprak Sistemleri, İskân Politikaları ve İlim-İrfan Geleneği",
    ],
    ("10. Sınıf", "Tarih", 3): [
        "1453-1683 Siyasi-Askerî Mücadeleleri, Yönetim-Ordu Yapısında Değişim ve Önemli İsyanlar",
        "Avrupa'nın Sömürgeci Politikaları ve Osmanlı'da Bilim, Kültür, Eğitim ve Sanat",
    ],
    ("11. Sınıf", "Tarih", 1): [
        "1683-1789 Siyasi-Askerî Mücadeleleri ve Lale Devri",
        "1755 Lizbon ve 1766 İstanbul Depremleri ile Sanayi Devrimi",
    ],
    ("11. Sınıf", "Tarih", 2): [
        "Fransız İhtilali'nin Etkileri ve 1789-1908 Siyasi-Askerî-İdari Gelişmeleri",
        "1789-1908 Döneminde Bilim, Sanat, Teknoloji ve Sanayileşme Çabaları",
    ],
    ("11. Sınıf", "Tarih", 3): [
        "1908-1918 Siyasi ve Askerî Gelişmeleri, Kitlesel Göç ve Salgınlar",
        "Osmanlı Devleti'nin İnsanlık Tarihine Katkıları",
    ],
    ("12. Sınıf", "T.C. İnkılap Tarihi ve Atatürkçülük", 1): [
        "Mustafa Kemal Paşa'nın Kişilik Özellikleri ve Millî Mücadele Hazırlık Süreci",
        "Millî Mücadele Muharebeleri, Diplomatik Zaferler ve Atatürk Dönemi İç-Dış Siyasi Gelişmeler",
    ],
    ("12. Sınıf", "T.C. İnkılap Tarihi ve Atatürkçülük", 2): [
        "Siyasi, Toplumsal, Hukuk, Sağlık, Ekonomi, Eğitim-Bilim ve Kültür Alanlarında İnkılaplar",
        "Türk Modernleşmesinin Atatürk İlkelerine Etkisi",
    ],
    ("12. Sınıf", "T.C. İnkılap Tarihi ve Atatürkçülük", 3): [
        "II. Dünya Savaşı'nın Neden-Sonuçları ve Türkiye'de İç-Dış Siyaset",
        "Soğuk Savaş'tan Küreselleşmeye Türkiye'nin Dış Politikası, Demokratikleşme ve Sosyal-Ekonomik-Bilimsel Gelişmeler",
    ],
    # ---------------- COĞRAFYA (9-10 TYT, 11-12 AYT) ---------------- #
    ("9. Sınıf", "Coğrafya", 1): [
        "Coğrafya Biliminin Konusu, Bölümleri, Önemi ve Gelişimi",
    ],
    ("9. Sınıf", "Coğrafya", 2): [
        "Mekânın Aynası Haritalar ve Mekânsal Bilgi Teknolojilerinin Bileşenleri",
        "Türkiye'nin Coğrafi Konumu",
    ],
    ("9. Sınıf", "Coğrafya", 3): [
        "Hava Olayları ve İklim Sisteminin Bileşen ve Değişkenleri",
        "İklim Türleri ve İklim Sisteminde Yaşanan Değişiklikler",
    ],
    ("9. Sınıf", "Coğrafya", 4): [
        "Nüfusun Dağılışı, Hareketleri, Demografik Dönüşüm Modeli, Nüfus Piramitleri ve Politikaları",
    ],
    ("9. Sınıf", "Coğrafya", 5): [
        "Ekonomik Faaliyetleri Etkileyen Coğrafi Faktörler",
    ],
    ("9. Sınıf", "Coğrafya", 6): [
        "Tehlike, Risk ve Afet Kavramları, Afetlerin Sınıflandırılması ve Bütüncül Afet Yönetimi",
    ],
    ("9. Sınıf", "Coğrafya", 7): [
        "Bölge ve Bölge Sınırı",
    ],
    ("10. Sınıf", "Coğrafya", 1): [
        "Coğrafi Bakış",
    ],
    ("10. Sınıf", "Coğrafya", 2): [
        "CBS ve Uzaktan Algılamanın Uygulama Alanları ile Mekânsal Verilerin Haritalara Aktarılması",
    ],
    ("10. Sınıf", "Coğrafya", 3): [
        "Tektonik Süreçler, İklim ve Kayaç Yapısının Aşınma-Çözünme Süreçlerine Etkisi",
        "Aşınım ve Birikim Yeryüzü Şekilleri, Saha Çalışması ve Beşerî Etkileşim",
    ],
    ("10. Sınıf", "Coğrafya", 4): [
        "Yerleşmelerin Kuruluşu, Gelişimi ve Fonksiyonları",
    ],
    ("10. Sınıf", "Coğrafya", 5): [
        "Ekonomik Faaliyetlerin Sınıflandırılması, Ekonomik Sektörler ve Türkiye Ekonomisinde Sektörler",
    ],
    ("10. Sınıf", "Coğrafya", 6): [
        "Afetlerle Mücadele, Afetlere Karşı Dirençli Yaşam Alanları, Korunma ve Afet Bilinci",
    ],
    ("10. Sınıf", "Coğrafya", 7): [
        "Türk Kültürünün Genel Özellikleri, Doğduğu-Yayıldığı Alanlar ve Ortak Kültürel Özellikler",
    ],
    ("11. Sınıf", "Coğrafya", 1): [
        "Mekânsal Sorunlar Karşısında Coğrafya Bilimi",
    ],
    ("11. Sınıf", "Coğrafya", 2): [
        "Web Tabanlı CBS Uygulamaları",
    ],
    ("11. Sınıf", "Coğrafya", 3): [
        "Su Kaynaklarının Sınıflandırılması, Türkiye'deki Su Kaynaklarının Etkileri ve Mavi Vatan",
    ],
    ("11. Sınıf", "Coğrafya", 4): [
        "Yerleşmelerin Mekânsal Organizasyonu, Hiyerarşi ve Yerel-Bölgesel-Küresel Etki Alanları",
    ],
    ("11. Sınıf", "Coğrafya", 5): [
        "Sürdürülebilir Tarım, Stratejik-Kritik Madenler, Enerji Kaynakları ve Sanayi Faaliyetlerinin Mekânsal Etkileri",
    ],
    ("11. Sınıf", "Coğrafya", 6): [
        "Gezegen Sınırı, Küresel İklim Değişikliği ve Türkiye'de Suyun Sürdürülebilir Kullanımı",
    ],
    ("11. Sınıf", "Coğrafya", 7): [
        "Enerji Arzı Ülkeleri, Türkiye'nin Kültürel Hinterlandı ve Bölgesel/Küresel Bağlantılar",
    ],
    ("12. Sınıf", "Coğrafya", 1): [
        "Geleceğin Dünyasında Coğrafya Bilimi",
    ],
    ("12. Sınıf", "Coğrafya", 2): [
        "Web Tabanlı CBS Uygulamaları ve Tematik Haritalar",
    ],
    ("12. Sınıf", "Coğrafya", 3): [
        "Toprak Oluşumu, Türkiye'de Toprakların Kullanımı ve Bitki Türlerinin Çeşitliliği-Dağılışı",
    ],
    ("12. Sınıf", "Coğrafya", 4): [
        "Kültür-Mekân Etkileşimi, Kültürel Peyzaj ve Sürdürülebilirlik",
    ],
    ("12. Sınıf", "Coğrafya", 5): [
        "Ulaşım Sistemleri, Küresel Ticaret, Türkiye'nin Dış Ticareti ve Turizm Faaliyetleri",
    ],
    ("12. Sınıf", "Coğrafya", 6): [
        "Çevre Sorunları, Çözüm Politikaları ile Doğal ve Kültürel Mirasın Korunması",
    ],
    ("12. Sınıf", "Coğrafya", 7): [
        "Uluslararası Birliktelik ve Anlaşmazlıklar ile Örnek Ülkelerde Ulaşım, Ticaret ve Turizm",
    ],
    # ---------------- FELSEFE (10 TYT, 11 AYT) ---------------- #
    ("10. Sınıf", "Felsefe", 1): [
        "Felsefenin Anlamı, Felsefi Düşüncenin ve Felsefi Sorunun Özellikleri",
        "Felsefenin Diğer Alanlarla İlişkisi, Bireysel ve Toplumsal İşlevi",
    ],
    ("10. Sınıf", "Felsefe", 2): [
        "Düşünme-Dil İlişkisi ile Mantık ve Argümantasyonun Temel Kavramları ve Yapısı",
    ],
    ("10. Sınıf", "Felsefe", 3): [
        "Varlık Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 4): [
        "Bilgi Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 5): [
        "Ahlak Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 6): [
        "Estetik ve Sanat Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 7): [
        "Siyaset Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 8): [
        "Din Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("10. Sınıf", "Felsefe", 9): [
        "Bilim Felsefesinin Konusu, Temel Kavramları ve Problemleri",
    ],
    ("11. Sınıf", "Felsefe", 1): [
        "Çevre ve İnsan İlişkisi ile Çevre Etiği (İnsan, Canlı ve Çevre Merkezci Etik)",
    ],
    ("11. Sınıf", "Felsefe", 2): [
        "Teknoloji ve İnsan Hayatı: Ontolojik ve Aksiyolojik Problemler",
    ],
    ("11. Sınıf", "Felsefe", 3): [
        "Akıl-İnanç İlişkisine Yönelik Felsefi Sorular, Problemler ve Argümanlar",
    ],
    ("11. Sınıf", "Felsefe", 4): [
        "Edebiyat-Felsefe İlişkisi ve Edebî Unsurlara Felsefi Bakış",
    ],
    ("11. Sınıf", "Felsefe", 5): [
        "Hayatın Anlamına Yönelik Felsefi Sorular (Mutluluk, Varoluş ve Kendi Olma) ve Argümanlar",
    ],
    ("11. Sınıf", "Felsefe", 6): [
        "Hukuk ve İnsan, Hukukun Kaynağı (Doğal ve Pozitif Hukuk) ve Ahlak-Hukuk İlişkisi",
    ],
    # ---------------- DİN KÜLTÜRÜ VE AHLAK BİLGİSİ ---------------- #
    ("9. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 1): [
        "İnsanın Yaratılışı, Doğruyu Arayan ve İbadet-Dua Eden Varlık Olarak İnsan",
    ],
    ("9. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 2): [
        "İman ve İmanın Mahiyeti, İslam'da İman Esasları ve İmanın Kazandırdıkları",
    ],
    ("9. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 3): [
        "İslam'da İbadetin Kapsamı, Temel İbadetler ve İnsan-İbadet İlişkisi",
    ],
    ("9. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 4): [
        "İslam'da Ahlakın Mahiyeti, Temel Unsurları ve Ahlaki Tutum ve Davranışlar",
    ],
    ("9. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 5): [
        "Hz. Muhammed'in Beşerî-Peygamberlik Yönü, Örnekliği ve Ehlibeyt Sevgisi",
    ],
    ("10. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 1): [
        "İslam Düşüncesinde Bilginin Kaynakları ve Allah-Âlem İlişkisi",
    ],
    ("10. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 2): [
        "Allah'ın Varlığının Delilleri ile İsim ve Sıfatları (Esmayıhüsna)",
    ],
    ("10. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 3): [
        "İslam'ın Tevhit İlkesi, Adalet-Eşitlik ve Barış Anlayışı",
    ],
    ("10. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 4): [
        "İnsan-Çevre-Ahlak ve Teknoloji-Ahlak İlişkisi",
    ],
    ("10. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 5): [
        "Dinî Yorum Farklılıklarının Sebepleri ve İtikadi-Siyasi-Fıkhi Yorumlar",
    ],
    ("11. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 1): [
        "İnsan ve Kader; Akıl, İrade ve Sorumluluk Sahibi Bir Varlık Olarak İnsan",
    ],
    ("11. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 2): [
        "Din, Felsefe, Bilim ve Sanat İlişkisi",
    ],
    ("11. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 3): [
        "Medeniyetin Oluşumu ve İslam Medeniyetinin İzleri, Bugünü ve Geleceği",
    ],
    ("11. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 4): [
        "İnançla İlgili Felsefi Yaklaşımlar, Kötülük Problemi ve Yeni Dinî Hareketler",
    ],
    ("11. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 5): [
        "Yahudilik ve Hristiyanlık",
    ],
    ("12. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 1): [
        "Kur'an-ı Kerim'in Tarihi, Ana Konuları, Anlaşılmasında Temel İlkeler ve Kültürümüz",
    ],
    ("12. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 2): [
        "İslam'da Aile, Aile İçi İletişim ve Ahlaki Değerler",
    ],
    ("12. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 3): [
        "Dinî Meselelerin Çözümünde Temel İlke-Yöntemler ile Gıda, Bağımlılık ve Günlük Hayat Meseleleri",
    ],
    ("12. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 4): [
        "Tasavvufi Düşüncenin Oluşumu, Kültürümüzde Tasavvufi Yorumlar ve Alevilik-Bektaşilik",
    ],
    ("12. Sınıf", "Din Kültürü ve Ahlak Bilgisi", 5): [
        "Hint ve Çin Dinleri (Hinduizm, Budizm, Sihizm, Konfüçyanizm, Taoizm)",
    ],
}


def load_excel_rows(xlsx_path: Path) -> dict[tuple[str, str, int], dict]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["Tüm Müfredat"]
    rows_by_key: dict[tuple[str, str, int], dict] = {}
    for row in list(ws.iter_rows(values_only=True))[4:]:
        if not row or not row[0] or not row[1]:
            continue
        sinif = clean_str(row[0])
        ders = clean_str(row[1])
        sira = int(float(row[2]))
        tema = clean_str(row[3])
        icerik = clean_str(row[4])
        saat = int(float(row[5])) if row[5] not in (None, "") else None
        kaynak = clean_str(row[6]) if len(row) > 6 else ""
        key = (sinif, ders, sira)
        if key in rows_by_key:
            raise ValueError(f"Mükerrer Excel satırı: {key}")
        rows_by_key[key] = {
            "sinif": sinif,
            "ders": ders,
            "sira": sira,
            "tema": tema,
            "icerik": icerik,
            "saat": saat,
            "kaynak": kaynak,
        }
    return rows_by_key


def format_kazanim(row: dict, extra_prefix: str = "") -> str:
    parts = [f"[TYMM 2026 · {row['sinif']} · {row['ders']}]"]
    if extra_prefix:
        parts.append(extra_prefix)
    parts.append(f"İçerik Çerçevesi: {row['icerik']}")
    if row["saat"]:
        parts.append(f"(Resmî süre: {row['saat']} ders saati)")
    return " ".join(parts)


def build_2028_topics(xlsx_path: Path, existing_json_path: Path) -> list[dict]:
    excel_rows = load_excel_rows(xlsx_path)
    existing_data = json.loads(existing_json_path.read_text(encoding="utf-8"))
    existing_topics = existing_data["topics"]

    covered_excel_keys: set[tuple[str, str, int]] = set()
    tyt_items: list[dict] = []
    ayt_items: list[dict] = []

    def add_rows(
        target_list: list[dict],
        session: str,
        puan_turu: str,
        test_grubu: str,
        app_ders: str,
        excel_ders: str,
        grades: list[str],
        custom_splits: dict[tuple[str, int], list[str]] | None = None,
        extra_prefix: str = "",
        sira_filter: set[int] | None = None,
    ) -> None:
        for sinif in grades:
            matching = sorted(
                (r for k, r in excel_rows.items() if k[0] == sinif and k[1] == excel_ders),
                key=lambda r: r["sira"],
            )
            for r in matching:
                if sira_filter is not None and r["sira"] not in sira_filter:
                    continue
                key = (r["sinif"], r["ders"], r["sira"])
                covered_excel_keys.add(key)
                if custom_splits is not None:
                    subtopics = custom_splits[(r["sinif"], r["sira"])]
                else:
                    subtopics = OFFICIAL_SPLITS[key]
                unite_label = f"{r['sinif']} · {r['tema']}"
                kazanim = format_kazanim(r, extra_prefix=extra_prefix)
                for konu in subtopics:
                    target_list.append(
                        {
                            "year": 2028,
                            "session": session,
                            "puan_turu": puan_turu,
                            "test_grubu": test_grubu,
                            "ders": app_ders,
                            "sinif": r["sinif"],
                            "unite": unite_label,
                            "konu": konu,
                            "kazanim": kazanim,
                            "agirlik": "",
                        }
                    )

    # ------------------------------------------------------------------ #
    # 1) TYT Müfredatı
    # ------------------------------------------------------------------ #
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Türkçe Testi",
        app_ders="Türkçe",
        excel_ders="Türk Dili ve Edebiyatı",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf"],
        custom_splits=TYT_TURKCE_SPLITS,
        extra_prefix="(TYT Türkçe Anlam & Dil Bilgisi kapsamı)",
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Temel Matematik Testi",
        app_ders="Matematik",
        excel_ders="Matematik",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Fizik",
        excel_ders="Fizik",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Kimya",
        excel_ders="Kimya",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Biyoloji",
        excel_ders="Biyoloji",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Tarih",
        excel_ders="Tarih",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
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
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Coğrafya",
        excel_ders="Coğrafya",
        grades=["9. Sınıf", "10. Sınıf"],
    )
    add_rows(
        tyt_items,
        session="TYT",
        puan_turu="TYT (Ortak)",
        test_grubu="Sosyal Bilimler Testi",
        app_ders="Felsefe",
        excel_ders="Felsefe",
        grades=["10. Sınıf"],
    )
    add_rows(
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
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SAY / EA",
        test_grubu="Matematik Testi",
        app_ders="Matematik",
        excel_ders="Matematik",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Fizik",
        excel_ders="Fizik",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Kimya",
        excel_ders="Kimya",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SAY",
        test_grubu="Fen Bilimleri Testi",
        app_ders="Biyoloji",
        excel_ders="Biyoloji",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 Testi",
        app_ders="Türk Dili ve Edebiyatı",
        excel_ders="Türk Dili ve Edebiyatı",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf", "12. Sınıf"],
        custom_splits=AYT_TDE_SPLITS,
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Tarih",
        excel_ders="Tarih",
        grades=["9. Sınıf", "10. Sınıf", "11. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Tarih",
        excel_ders="T.C. İnkılap Tarihi ve Atatürkçülük",
        grades=["12. Sınıf"],
        sira_filter={1, 2},
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Tarih",
        excel_ders="T.C. İnkılap Tarihi ve Atatürkçülük",
        grades=["12. Sınıf"],
        sira_filter={3},
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="EA / SÖZ",
        test_grubu="Edebiyat-Sosyal-1 & Sosyal-2",
        app_ders="Coğrafya",
        excel_ders="Coğrafya",
        grades=["11. Sınıf", "12. Sınıf"],
    )
    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Felsefe",
        excel_ders="Felsefe",
        grades=["11. Sınıf"],
    )

    # Excel'de yer almayan seçmeli AYT Felsefe Grubu derslerini (Mantık, Psikoloji, Sosyoloji) koru
    for ders_name in ("Mantık", "Psikoloji", "Sosyoloji"):
        for t in existing_topics:
            if t["session"] == "AYT" and t["ders"] == ders_name:
                ayt_items.append({k: v for k, v in t.items() if k not in ("id", "sira")})

    add_rows(
        ayt_items,
        session="AYT",
        puan_turu="SÖZ",
        test_grubu="Sosyal Bilimler-2 Testi",
        app_ders="Din Kültürü",
        excel_ders="Din Kültürü ve Ahlak Bilgisi",
        grades=["11. Sınıf", "12. Sınıf"],
    )

    # ------------------------------------------------------------------ #
    # 3) YDT Müfredatı (mevcut 2028 verisinden koru; İletişimsel Beceriler
    #    ünitesindeki bitişik olmayan sırayı düzelt)
    # ------------------------------------------------------------------ #
    ydt_raw = [t for t in existing_topics if t["session"] == "YDT"]
    ydt_ordered: list[dict] = []
    seen_ydt_units: dict[tuple[str, str], list[dict]] = {}
    for t in ydt_raw:
        key = (t["ders"], t["unite"])
        seen_ydt_units.setdefault(key, []).append(t)
    for group in seen_ydt_units.values():
        for t in group:
            ydt_ordered.append({k: v for k, v in t.items() if k not in ("id", "sira")})

    # Tüm 153 Excel satırının eksiksiz işlendiğini doğrula
    missing = set(excel_rows.keys()) - covered_excel_keys
    if missing:
        raise RuntimeError(f"Excel'de işlenmeyen satırlar var ({len(missing)}): {sorted(missing)}")

    # Sıra numaralarını ve benzersiz ID'leri oturum bazında yeniden ata
    final_topics: list[dict] = []
    for session_code, group_items in (
        ("TYT", tyt_items),
        ("AYT", ayt_items),
        ("YDT", ydt_ordered),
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
                    "konu": item["konu"],
                    "kazanim": item["kazanim"],
                    "agirlik": item.get("agirlik", ""),
                }
            )

    return final_topics


def main() -> None:
    parser = argparse.ArgumentParser(description="TYMM 2026 Excel -> data/mufredat_2028.json")
    parser.add_argument("--xlsx", type=Path, default=DEFAULT_XLSX_PATH, help="Kaynak TYMM Excel yolu")
    parser.add_argument("--out", type=Path, default=DEFAULT_JSON_PATH, help="Hedef JSON yolu")
    args = parser.parse_args()

    if not args.xlsx.exists():
        raise FileNotFoundError(f"Kaynak Excel bulunamadı: {args.xlsx}")

    topics = build_2028_topics(args.xlsx, args.out)
    payload = {
        "year": 2028,
        "source": "TYMM_Lise_9-12_Mufredat_Tablosu_2026.xlsx (MEB / TTKB 2026)",
        "total_topics": len(topics),
        "topics": topics,
    }
    args.out.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    by_sess = {}
    for t in topics:
        by_sess[t["session"]] = by_sess.get(t["session"], 0) + 1
    print(f"2028 TYMM müfredatı güncellendi -> {args.out} ({len(topics)} konu: {by_sess})")


if __name__ == "__main__":
    main()
