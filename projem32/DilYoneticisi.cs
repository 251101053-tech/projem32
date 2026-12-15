using System.Collections.Generic;

namespace projem32
{
    public static class DilYoneticisi
    {
        public static string AktifDil = "TR";

        private static Dictionary<string, string> trSozluk = new Dictionary<string, string>()
        {
            {"Baslik", "RAY OTOMOTİV | Ağır Vasıta & Tır Servis Otomasyonu"},
            {"FirmaUstBaslik", "RAY OTOMOTİV — AĞIR VASITA & TIR SERVİSİ"},
            {"FirmaAltSlogan", "SCANIA • VOLVO • MERCEDES • MAN • DAF • FORD TRUCKS | 7/24 Yetkili & Özel Servis"},
            {"TabServis", "Servis İşlemleri"},
            {"TabMusteri", "Müşteriler"},
            {"TabTir", "Tırlar"},
            {"TabMarka", "Marka & Katalog"},
            {"TabRapor", "Rapor & Excel"},
            {"TabAyarlar", "Ayarlar"},

            {"BtnEkle", "EKLE"},
            {"BtnGuncelle", "GÜNCELLE"},
            {"BtnSil", "SİL"},
            {"BtnTemizle", "TEMİZLE"},
            {"BtnExcel", "EXCEL İNDİR (.XLSX)"},
            {"BtnFiltrele", "FİLTRELE"},
            {"BtnTumunuGoster", "TÜMÜ"},
            {"BtnCikis", "OTURUMU KAPAT / KULLANICI DEĞİŞTİR"},

            {"LblAra", "Hızlı Arama..."},
            {"LblPlaka", "Tır Plakası"},
            {"LblIslem", "Bakım / İşlem"},
            {"LblUsta", "Sorumlu Usta"},
            {"LblListeFiyat", "Liste Fiyatı (TL)"},
            {"LblIskonto", "İskonto (%) [Yetkili]"},
            {"LblNetTutar", "Net Tutar (TL)"},
            {"LblDurum", "Durum"},

            {"LblFirma", "Firma Adı"},
            {"LblYetkili", "Yetkili Kişi"},
            {"LblTelefon", "Telefon"},
            {"LblSehir", "Şehir"},

            {"LblMusteriSec", "Müşteri Firma"},
            {"LblMarkaSec", "Tır Markası"},
            {"LblModel", "Model"},
            {"LblKm", "Kilometre"},

            {"LblKatAdi", "İşlem Adı"},
            {"LblKatFiyat", "Birim Fiyat (TL)"},
            {"LblDilSec", "Uygulama Dili / Language"},
            {"LblTemaSec", "Görünüm Teması"},

            {"MsgBasarili", "İşlem başarıyla kaydedildi!"},
            {"MsgSilOnay", "Seçili kaydı silmek istiyor musunuz?"},
            {"MsgSecimYap", "Lütfen tablodan bir satır seçin!"},
            {"MsgBosAlan", "Lütfen zorunlu alanları doldurun!"},
            {"MsgExcelBasarili", "Excel raporu başarıyla oluşturuldu!"}
        };

        private static Dictionary<string, string> enSozluk = new Dictionary<string, string>()
        {
            {"Baslik", "RAY AUTOMOTIVE | Truck Service Automation"},
            {"FirmaUstBaslik", "RAY AUTOMOTIVE — HEAVY DUTY & TRUCK SERVICE"},
            {"FirmaAltSlogan", "SCANIA • VOLVO • MERCEDES • MAN • DAF • FORD TRUCKS | 24/7 Authorized Service"},
            {"TabServis", "Service Orders"},
            {"TabMusteri", "Customers"},
            {"TabTir", "Trucks"},
            {"TabMarka", "Brands & Catalog"},
            {"TabRapor", "Reports & Excel"},
            {"TabAyarlar", "Settings"},

            {"BtnEkle", "ADD"},
            {"BtnGuncelle", "UPDATE"},
            {"BtnSil", "DELETE"},
            {"BtnTemizle", "CLEAR"},
            {"BtnExcel", "EXPORT EXCEL (.XLSX)"},
            {"BtnFiltrele", "FILTER"},
            {"BtnTumunuGoster", "SHOW ALL"},
            {"BtnCikis", "LOGOUT / SWITCH USER"},

            {"LblAra", "Quick Search..."},
            {"LblPlaka", "Truck Plate"},
            {"LblIslem", "Service Operation"},
            {"LblUsta", "Technician"},
            {"LblListeFiyat", "List Price (TL)"},
            {"LblIskonto", "Discount (%) [Admin]"},
            {"LblNetTutar", "Net Amount (TL)"},
            {"LblDurum", "Status"},

            {"LblFirma", "Company Name"},
            {"LblYetkili", "Contact Person"},
            {"LblTelefon", "Phone"},
            {"LblSehir", "City"},

            {"LblMusteriSec", "Customer Company"},
            {"LblMarkaSec", "Truck Brand"},
            {"LblModel", "Model"},
            {"LblKm", "Mileage (KM)"},

            {"LblKatAdi", "Service Name"},
            {"LblKatFiyat", "Unit Price (TL)"},
            {"LblDilSec", "Application Language"},
            {"LblTemaSec", "Appearance Theme"},

            {"MsgBasarili", "Record saved successfully!"},
            {"MsgSilOnay", "Do you want to delete the selected record?"},
            {"MsgSecimYap", "Please select a row from the table!"},
            {"MsgBosAlan", "Please fill in all required fields!"},
            {"MsgExcelBasarili", "Excel report exported successfully!"}
        };

        public static string Cevir(string anahtar)
        {
            var sozluk = AktifDil == "TR" ? trSozluk : enSozluk;
            return sozluk.ContainsKey(anahtar) ? sozluk[anahtar] : anahtar;
        }
    }
}