using System;
using System.Data;
using System.Data.SQLite;
using System.IO;

namespace projem32
{
    public static class Veritabani
    {
        public static string dbDosyasi = "RayOtomotivV3.db";
        public static string BaglantiCumlesi = $"Data Source={dbDosyasi};Version=3;";

        public static void Baslat()
        {
            bool yeniOlusturuldu = !File.Exists(dbDosyasi);
            if (yeniOlusturuldu)
            {
                SQLiteConnection.CreateFile(dbDosyasi);
            }

            using (var baglanti = new SQLiteConnection(BaglantiCumlesi))
            {
                baglanti.Open();

                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS Kullanicilar (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    KullaniciAdi TEXT NOT NULL UNIQUE,
                    Sifre TEXT NOT NULL,
                    AdSoyad TEXT NOT NULL,
                    Rol TEXT NOT NULL
                );");

                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS Musteriler (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    FirmaAdi TEXT NOT NULL,
                    YetkiliKisi TEXT NOT NULL,
                    Telefon TEXT NOT NULL,
                    Sehir TEXT
                );");

                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS TirMarkalari (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    MarkaAdi TEXT NOT NULL UNIQUE,
                    Mensei TEXT,
                    KampanyaNotu TEXT
                );");

                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS Tirlar (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    MusteriId INTEGER NOT NULL,
                    MarkaId INTEGER NOT NULL,
                    Plaka TEXT NOT NULL UNIQUE,
                    Model TEXT NOT NULL,
                    Kilometre INTEGER,
                    FotoYolu TEXT,
                    FOREIGN KEY (MusteriId) REFERENCES Musteriler(Id) ON DELETE CASCADE,
                    FOREIGN KEY (MarkaId) REFERENCES TirMarkalari(Id)
                );");

                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS BakimKatalogu (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    IslemAdi TEXT NOT NULL,
                    BirimFiyat REAL NOT NULL
                );");

                // Sökülen Eski Parça + Müşterideki Sorun + Bizim Taktığımız Marka & Seri No
                Calistir(baglanti, @"
                CREATE TABLE IF NOT EXISTS ServisEmirleri (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    TirId INTEGER NOT NULL,
                    IslemId INTEGER NOT NULL,
                    MusteriSorunu TEXT,
                    SokulenParca TEXT,
                    TakilanMarka TEXT,
                    TakilanSeriNo TEXT,
                    UstaAdi TEXT NOT NULL,
                    ListeFiyati REAL NOT NULL,
                    IskontoOrani REAL NOT NULL DEFAULT 0,
                    NetTutar REAL NOT NULL,
                    Durum TEXT NOT NULL,
                    GirisTarihi TEXT NOT NULL,
                    FOREIGN KEY (TirId) REFERENCES Tirlar(Id) ON DELETE CASCADE,
                    FOREIGN KEY (IslemId) REFERENCES BakimKatalogu(Id)
                );");

                if (yeniOlusturuldu)
                {
                    OrnekVerileriYukle(baglanti);
                }
            }
        }

        private static void Calistir(SQLiteConnection baglanti, string sorgu)
        {
            using (var komut = new SQLiteCommand(sorgu, baglanti))
                komut.ExecuteNonQuery();
        }

        private static void OrnekVerileriYukle(SQLiteConnection baglanti)
        {
            Calistir(baglanti, "INSERT INTO Kullanicilar (KullaniciAdi, Sifre, AdSoyad, Rol) VALUES ('admin', '1234', 'Ahmet Ray (Yetkili Müdür)', 'Yetkili');");
            Calistir(baglanti, "INSERT INTO Kullanicilar (KullaniciAdi, Sifre, AdSoyad, Rol) VALUES ('usta', '1234', 'Mehmet Usta (Teknisyen)', 'Personel');");

            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('SCANIA', 'İsveç', 'SCANIA V8 & R Serisi Motor Bakımında %15 İndirim!');");
            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('VOLVO TRUCKS', 'İsveç', 'VOLVO FH16 Şanzıman Yağ Değişimi + Ücretsiz Arıza Tespiti!');");
            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('MERCEDES-BENZ', 'Almanya', 'ACTROS Fren Balatası ve Disk Setlerinde Özel Fiyat!');");
            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('MAN', 'Almanya', 'MAN TGX Euro 6 AdBlue ve DPF Temizliğinde Kampanya!');");
            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('DAF', 'Hollanda', 'DAF XF Filo Bakım Anlaşmalarında %20 İşçilik Avantajı!');");
            Calistir(baglanti, "INSERT INTO TirMarkalari (MarkaAdi, Mensei, KampanyaNotu) VALUES ('FORD TRUCKS', 'Türkiye', 'F-MAX Ağır Bakım Paketinde Ücretsiz Ön Takım Kontrolü!');");

            Calistir(baglanti, "INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES ('Yağ Filtresi ve Motor Yağı Değişimi', 15000);");
            Calistir(baglanti, "INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES ('Retarder ve Şanzıman Bakımı', 22000);");
            Calistir(baglanti, "INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES ('Fren Körüğü ve Balata Değişimi', 12000);");
            Calistir(baglanti, "INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES ('AdBlue & DPF Emisyon Temizliği', 8000);");
            Calistir(baglanti, "INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES ('Bilgisayarlı Arıza Tespiti', 2500);");

            Calistir(baglanti, "INSERT INTO Musteriler (FirmaAdi, YetkiliKisi, Telefon, Sehir) VALUES ('Akdeniz Uluslararası Nakliyat', 'Hakan Yılmaz', '0532 444 11 22', 'Mersin');");
            Calistir(baglanti, "INSERT INTO Musteriler (FirmaAdi, YetkiliKisi, Telefon, Sehir) VALUES ('Toros Lojistik A.Ş.', 'Hasan Kaya', '0533 555 33 44', 'Adana');");

            Calistir(baglanti, "INSERT INTO Tirlar (MusteriId, MarkaId, Plaka, Model, Kilometre, FotoYolu) VALUES (1, 1, '33 ABC 101', 'R500 V8', 340000, '');");
            Calistir(baglanti, "INSERT INTO Tirlar (MusteriId, MarkaId, Plaka, Model, Kilometre, FotoYolu) VALUES (1, 2, '33 XYZ 202', 'FH 540', 210000, '');");
            Calistir(baglanti, "INSERT INTO Tirlar (MusteriId, MarkaId, Plaka, Model, Kilometre, FotoYolu) VALUES (2, 3, '01 TRS 999', 'Actros 1851', 480000, '');");

            string bugun = DateTime.Now.ToString("yyyy-MM-dd");
            Calistir(baglanti, $"INSERT INTO ServisEmirleri (TirId, IslemId, MusteriSorunu, SokulenParca, TakilanMarka, TakilanSeriNo, UstaAdi, ListeFiyati, IskontoOrani, NetTutar, Durum, GirisTarihi) VALUES (1, 1, 'Yağ filtresi patlak, yağ kaçırıyor', 'Yan Sanayi (HG-104)', 'MANN-FILTER', 'MN-884120-RAY', 'Ahmet Usta', 15000, 10, 13500, 'Teslim Edildi', '{bugun}');");
            Calistir(baglanti, $"INSERT INTO ServisEmirleri (TirId, IslemId, MusteriSorunu, SokulenParca, TakilanMarka, TakilanSeriNo, UstaAdi, ListeFiyati, IskontoOrani, NetTutar, Durum, GirisTarihi) VALUES (2, 3, 'Sağ arka fren körüğü hava kaçırıyor', 'Eski Körük (KN-552)', 'WABCO', 'WB-449012-RAY', 'Mehmet Usta', 12000, 0, 12000, 'Tamirde', '{bugun}');");
        }

        public static DataTable VeriGetir(string sorgu, SQLiteParameter[] parametreler = null)
        {
            using (var baglanti = new SQLiteConnection(BaglantiCumlesi))
            {
                baglanti.Open();
                using (var komut = new SQLiteCommand(sorgu, baglanti))
                {
                    if (parametreler != null)
                        komut.Parameters.AddRange(parametreler);

                    using (var adapter = new SQLiteDataAdapter(komut))
                    {
                        DataTable dt = new DataTable();
                        adapter.Fill(dt);
                        return dt;
                    }
                }
            }
        }

        public static int KomutCalistir(string sorgu, SQLiteParameter[] parametreler = null)
        {
            using (var baglanti = new SQLiteConnection(BaglantiCumlesi))
            {
                baglanti.Open();
                using (var komut = new SQLiteCommand(sorgu, baglanti))
                {
                    if (parametreler != null)
                        komut.Parameters.AddRange(parametreler);

                    return komut.ExecuteNonQuery();
                }
            }
        }
    }
}