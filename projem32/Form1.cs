using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using ClosedXML.Excel;
using MaterialSkin;
using MaterialSkin.Controls;

namespace projem32
{
    public partial class Form1 : MaterialForm
    {
        private readonly MaterialSkinManager materialSkinManager;
        private readonly string aktifKullaniciAd;
        private readonly string aktifRol;
        private bool YetkiliMi => aktifRol == "Yetkili";

        // YENİ MİMARİ: SOL SIDEBAR + ÜST KPI KARTLARI + İÇERİK ALANI
        private Panel pnlSidebar, pnlTopBar, pnlKpiStrip, pnlMainContent;
        private Label lblMarkaAdi, lblMarkaSlogan, lblSayfaBaslik, lblKullaniciBilgi;
        private Label lblKpiAracDeger, lblKpiParcaDeger, lblKpiMusteriDeger, lblKpiCiroDeger;

        private Button btnNavServis, btnNavMusteri, btnNavTir, btnNavMarka, btnNavRapor, btnNavAyarlar;
        private Panel pnlSayfaServis, pnlSayfaMusteri, pnlSayfaTir, pnlSayfaMarka, pnlSayfaRapor, pnlSayfaAyarlar;
        private string aktifSayfa = "Servis";

        // --- SAYFA 1: SERVİS & PARÇA GARANTİ TAKİBİ ---
        private MaterialComboBox cmbServisTir, cmbServisIslem, cmbServisDurum;
        private MaterialButton btnHizliPlakaEkle;
        private MaterialTextBox txtMusteriSorunu, txtSokulenParca, txtTakilanMarka, txtTakilanSeriNo;
        private MaterialTextBox txtServisUsta, txtListeFiyat, txtIskonto, txtNetTutar, txtServisAra;
        private MaterialButton btnServisEkle, btnServisGuncelle, btnServisSil, btnServisTemizle;
        private DataGridView dgvServis;
        private DataTable dtServisCache;
        private int seciliServisId = -1;
        private bool fiyatGuncelleniyor = false;

        // --- SAYFA 2: MÜŞTERİLER ---
        private MaterialTextBox txtMusFirma, txtMusYetkili, txtMusTel, txtMusSehir, txtMusAra;
        private MaterialButton btnMusEkle, btnMusGuncelle, btnMusSil, btnMusTemizle;
        private DataGridView dgvMusteri;
        private DataTable dtMusteriCache;
        private int seciliMusteriId = -1;

        // --- SAYFA 3: TIRLAR & FOTOĞRAF ---
        private MaterialComboBox cmbTirMusteri, cmbTirMarka;
        private MaterialTextBox txtTirPlaka, txtTirModel, txtTirKm, txtTirAra;
        private MaterialButton btnTirFotoSec, btnTirEkle, btnTirGuncelle, btnTirSil, btnTirTemizle;
        private PictureBox pbTirFoto;
        private string seciliFotoYolu = "";
        private DataGridView dgvTir;
        private DataTable dtTirCache;
        private int seciliTirId = -1;

        // --- SAYFA 4: MARKA & KATALOG ---
        private MaterialTextBox txtMarkaKampanya;
        private MaterialButton btnKampanyaGuncelle;
        private DataGridView dgvMarkalar;
        private int seciliMarkaId = -1;

        private MaterialTextBox txtKatIslemAdi, txtKatFiyat;
        private MaterialButton btnKatEkle, btnKatSil;
        private DataGridView dgvKatalog;
        private int seciliKatalogId = -1;

        // --- SAYFA 5: RAPOR & EXCEL ---
        private DateTimePicker dtpBaslangic, dtpBitis;
        private MaterialButton btnRaporFiltrele, btnRaporTumu, btnExcelAktar;
        private Label lblOzetIslem, lblOzetCiro;
        private DataGridView dgvRapor;

        // --- SAYFA 6: AYARLAR ---
        private MaterialComboBox cmbDil, cmbTema;
        private MaterialButton btnOturumKapat;
        private Label lblDilBaslik, lblTemaBaslik, lblYetkiOzeti;

        // RENK PALETİ (Endüstriyel Lacivert & Kehribar Altın)
        private readonly Color RenkSidebar = Color.FromArgb(18, 24, 38);
        private readonly Color RenkSidebarAktif = Color.FromArgb(31, 41, 55);
        private readonly Color RenkVurgu = Color.FromArgb(245, 158, 11);
        private readonly Color RenkArkaPlan = Color.FromArgb(241, 245, 249);

        public Form1(string kullaniciAd = "Ahmet Ray", string rol = "Yetkili")
        {
            aktifKullaniciAd = kullaniciAd;
            aktifRol = rol;

            Veritabani.Baslat();

            materialSkinManager = MaterialSkinManager.Instance;
            materialSkinManager.AddFormToManage(this);
            materialSkinManager.Theme = MaterialSkinManager.Themes.LIGHT;
            materialSkinManager.ColorScheme = new ColorScheme(
                Primary.BlueGrey900, Primary.BlueGrey900,
                Primary.BlueGrey600, Accent.Amber700,
                TextShade.WHITE
            );

            this.Size = new Size(1340, 840);
            this.MinimumSize = new Size(1080, 700);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.WindowState = FormWindowState.Maximized;
            this.BackColor = RenkArkaPlan;

            ArayuzuOlustur();
            VerileriYukle();
            DiliUygula();
            SayfaGecisi("Servis");
        }

        private void Form1_Load(object sender, EventArgs e) { }

        private void ArayuzuOlustur()
        {
            // 1. SOL DİKEY NAVİGASYON MENÜSÜ (SIDEBAR)
            pnlSidebar = new Panel
            {
                Dock = DockStyle.Left,
                Width = 235,
                BackColor = RenkSidebar
            };

            Panel pnlLogoKutu = new Panel
            {
                Dock = DockStyle.Top,
                Height = 96,
                BackColor = Color.FromArgb(13, 18, 30),
                Padding = new Padding(16, 14, 12, 10)
            };

            Panel pnlAltinCizgi = new Panel { Dock = DockStyle.Left, Width = 4, BackColor = RenkVurgu };
            lblMarkaAdi = new Label
            {
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                Location = new Point(16, 16),
                AutoSize = true
            };
            lblMarkaSlogan = new Label
            {
                ForeColor = Color.FromArgb(148, 163, 184),
                Font = new Font("Segoe UI", 8F),
                Location = new Point(16, 44),
                Size = new Size(195, 36)
            };
            pnlLogoKutu.Controls.AddRange(new Control[] { pnlAltinCizgi, lblMarkaAdi, lblMarkaSlogan });

            // Menü Butonları (Aşağıdan yukarıya eklenip Dock.Top ile sıralanacak)
            btnNavAyarlar = SidebarButonuOlustur("⚙   Sistem Ayarları", "Ayarlar");
            btnNavRapor = SidebarButonuOlustur("📊   Rapor & Excel", "Rapor");
            btnNavMarka = SidebarButonuOlustur("🏷   Marka & Fiyatlar", "Marka");
            btnNavTir = SidebarButonuOlustur("🚛   Tır Filosu & Foto", "Tir");
            btnNavMusteri = SidebarButonuOlustur("🏢   Müşteri Firmalar", "Musteri");
            btnNavServis = SidebarButonuOlustur("🔧   Servis & Garanti", "Servis");

            // Alt Kullanıcı Yetki Kartı
            Panel pnlKullaniciAlt = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 74,
                BackColor = Color.FromArgb(13, 18, 30),
                Padding = new Padding(14, 10, 14, 10)
            };
            lblKullaniciBilgi = new Label
            {
                Dock = DockStyle.Fill,
                ForeColor = YetkiliMi ? Color.FromArgb(52, 211, 153) : Color.FromArgb(251, 191, 36),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Bold),
                Text = YetkiliMi
                    ? $"● {aktifKullaniciAd}\n   YETKİLİ YÖNETİCİ"
                    : $"● {aktifKullaniciAd}\n   SERVİS PERSONELİ"
            };
            pnlKullaniciAlt.Controls.Add(lblKullaniciBilgi);

            pnlSidebar.Controls.AddRange(new Control[] {
                btnNavAyarlar, btnNavRapor, btnNavMarka, btnNavTir, btnNavMusteri, btnNavServis,
                pnlLogoKutu, pnlKullaniciAlt
            });

            // 2. ÜST BAŞLIK ÇUBUĞU (TOP BAR)
            pnlTopBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 52,
                BackColor = Color.White,
                Padding = new Padding(18, 0, 18, 0)
            };
            lblSayfaBaslik = new Label
            {
                Dock = DockStyle.Left,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 12.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Padding = new Padding(0, 12, 0, 0)
            };
            Label lblTarihSaat = new Label
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                Text = $"📅 {DateTime.Now:dd MMMM yyyy}  |  7/24 Ağır Vasıta Destek",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(100, 116, 139),
                Padding = new Padding(0, 16, 0, 0)
            };
            pnlTopBar.Controls.AddRange(new Control[] { lblSayfaBaslik, lblTarihSaat });

            // 3. ÜST CANLI KPI ÖZET KARTLARI (4 KART)
            pnlKpiStrip = new Panel
            {
                Dock = DockStyle.Top,
                Height = 84,
                BackColor = RenkArkaPlan,
                Padding = new Padding(14, 10, 14, 4)
            };

            TableLayoutPanel tlpKpi = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 1
            };
            tlpKpi.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpKpi.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpKpi.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpKpi.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            tlpKpi.Controls.Add(KpiKartiOlustur("SERVİSTEKİ ARAÇLAR", Color.FromArgb(245, 158, 11), out lblKpiAracDeger), 0, 0);
            tlpKpi.Controls.Add(KpiKartiOlustur("GARANTİLİ PARÇA KAYDI", Color.FromArgb(59, 130, 246), out lblKpiParcaDeger), 1, 0);
            tlpKpi.Controls.Add(KpiKartiOlustur("KAYITLI FİLO / MÜŞTERİ", Color.FromArgb(139, 92, 246), out lblKpiMusteriDeger), 2, 0);
            tlpKpi.Controls.Add(KpiKartiOlustur("TOPLAM NET CİRO", Color.FromArgb(16, 185, 129), out lblKpiCiroDeger), 3, 0);

            pnlKpiStrip.Controls.Add(tlpKpi);

            // 4. ANA İÇERİK PANELİ (SAYFALAR BURADA AÇILIR)
            pnlMainContent = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = RenkArkaPlan,
                Padding = new Padding(8, 4, 8, 8)
            };

            pnlSayfaServis = new Panel { Dock = DockStyle.Fill };
            pnlSayfaMusteri = new Panel { Dock = DockStyle.Fill };
            pnlSayfaTir = new Panel { Dock = DockStyle.Fill };
            pnlSayfaMarka = new Panel { Dock = DockStyle.Fill };
            pnlSayfaRapor = new Panel { Dock = DockStyle.Fill };
            pnlSayfaAyarlar = new Panel { Dock = DockStyle.Fill };

            pnlMainContent.Controls.AddRange(new Control[] {
                pnlSayfaServis, pnlSayfaMusteri, pnlSayfaTir, pnlSayfaMarka, pnlSayfaRapor, pnlSayfaAyarlar
            });

            this.Controls.Add(pnlMainContent);
            this.Controls.Add(pnlKpiStrip);
            this.Controls.Add(pnlTopBar);
            this.Controls.Add(pnlSidebar);

            ServisSekmesiniKur();
            MusteriSekmesiniKur();
            TirSekmesiniKur();
            MarkaVeKatalogSekmesiniKur();
            RaporSekmesiniKur();
            AyarlarSekmesiniKur();
        }

        private Button SidebarButonuOlustur(string metin, string sayfaKodu)
        {
            Button btn = new Button
            {
                Dock = DockStyle.Top,
                Height = 50,
                Text = "  " + metin,
                TextAlign = ContentAlignment.MiddleLeft,
                FlatStyle = FlatStyle.Flat,
                BackColor = RenkSidebar,
                ForeColor = Color.FromArgb(203, 213, 225),
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Tag = sayfaKodu
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(30, 41, 59);
            btn.Click += (s, e) => SayfaGecisi(sayfaKodu);
            return btn;
        }

        private Panel KpiKartiOlustur(string baslik, Color seritRengi, out Label lblDeger)
        {
            Panel kart = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.White,
                Margin = new Padding(4, 0, 4, 0)
            };

            Panel serit = new Panel { Dock = DockStyle.Left, Width = 5, BackColor = seritRengi };
            Label lblBas = new Label
            {
                Text = baslik,
                Location = new Point(14, 10),
                AutoSize = true,
                Font = new Font("Segoe UI", 7.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(100, 116, 139)
            };
            lblDeger = new Label
            {
                Text = "0",
                Location = new Point(14, 30),
                AutoSize = true,
                Font = new Font("Segoe UI", 13F, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42)
            };

            kart.Controls.AddRange(new Control[] { serit, lblBas, lblDeger });
            return kart;
        }

        private void SayfaGecisi(string sayfa)
        {
            aktifSayfa = sayfa;
            pnlSayfaServis.Visible = sayfa == "Servis";
            pnlSayfaMusteri.Visible = sayfa == "Musteri";
            pnlSayfaTir.Visible = sayfa == "Tir";
            pnlSayfaMarka.Visible = sayfa == "Marka";
            pnlSayfaRapor.Visible = sayfa == "Rapor";
            pnlSayfaAyarlar.Visible = sayfa == "Ayarlar";

            var butonlar = new[] { btnNavServis, btnNavMusteri, btnNavTir, btnNavMarka, btnNavRapor, btnNavAyarlar };
            foreach (var b in butonlar)
            {
                bool secili = b.Tag.ToString() == sayfa;
                b.BackColor = secili ? RenkSidebarAktif : RenkSidebar;
                b.ForeColor = secili ? RenkVurgu : Color.FromArgb(203, 213, 225);
            }

            switch (sayfa)
            {
                case "Servis": lblSayfaBaslik.Text = "🔧  Servis İşlemleri & Parça Garanti Kontrol Merkezi"; break;
                case "Musteri": lblSayfaBaslik.Text = "🏢  Kayıtlı Lojistik Firmaları & Müşteri Yönetimi"; break;
                case "Tir": lblSayfaBaslik.Text = "🚛  Ağır Vasıta Filo Kayıtları & Araç Görselleri"; break;
                case "Marka": lblSayfaBaslik.Text = "🏷  Anlaşmalı Tır Markaları & Standart Bakım Fiyatları"; break;
                case "Rapor": lblSayfaBaslik.Text = "📊  Garanti Geçmişi, Ciro Analizi & Excel Aktarımı"; break;
                case "Ayarlar": lblSayfaBaslik.Text = "⚙  Sistem Tercihleri, Dil & Yetki Yönetimi"; break;
            }
        }

        private void KpiGuncelle()
        {
            try
            {
                DataTable dtAktif = Veritabani.VeriGetir("SELECT COUNT(*) FROM ServisEmirleri WHERE Durum != 'Teslim Edildi'");
                DataTable dtParca = Veritabani.VeriGetir("SELECT COUNT(*) FROM ServisEmirleri");
                DataTable dtMus = Veritabani.VeriGetir("SELECT COUNT(*) FROM Musteriler");
                DataTable dtTir = Veritabani.VeriGetir("SELECT COUNT(*) FROM Tirlar");
                DataTable dtCiro = Veritabani.VeriGetir("SELECT IFNULL(SUM(NetTutar), 0) FROM ServisEmirleri");

                lblKpiAracDeger.Text = $"{dtAktif.Rows[0][0]} Aktif İşlem";
                lblKpiParcaDeger.Text = $"{dtParca.Rows[0][0]} Seri No Kaydı";
                lblKpiMusteriDeger.Text = $"{dtMus.Rows[0][0]} Firma / {dtTir.Rows[0][0]} Tır";

                decimal ciro = Convert.ToDecimal(dtCiro.Rows[0][0]);
                lblKpiCiroDeger.Text = YetkiliMi ? $"{ciro:N0} TL" : "🔒 Yetkiliye Özel";
            }
            catch { }
        }

        private DataGridView TabloOlustur()
        {
            var dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ReadOnly = true,
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = Color.FromArgb(226, 232, 240),
                RowTemplate = { Height = 34 }
            };
            dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(18, 24, 38);
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 8.5F, FontStyle.Bold);
            dgv.ColumnHeadersHeight = 36;
            dgv.EnableHeadersVisualStyles = false;

            dgv.DefaultCellStyle.BackColor = Color.White;
            dgv.DefaultCellStyle.ForeColor = Color.FromArgb(15, 23, 42);
            dgv.DefaultCellStyle.Font = new Font("Segoe UI", 8.5F);
            dgv.DefaultCellStyle.SelectionBackColor = Color.FromArgb(245, 158, 11);
            dgv.DefaultCellStyle.SelectionForeColor = Color.FromArgb(15, 23, 42);

            dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgv.AlternatingRowsDefaultCellStyle.ForeColor = Color.FromArgb(15, 23, 42);

            dgv.DataBindingComplete += (s, e) =>
            {
                if (dgv.Columns.Count > 1)
                    dgv.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            };

            return dgv;
        }

        private void TumTabloRenkleriniGuncelle(bool koyuTema)
        {
            var tablolar = new List<DataGridView> { dgvServis, dgvMusteri, dgvTir, dgvMarkalar, dgvKatalog, dgvRapor };
            foreach (var dgv in tablolar)
            {
                if (dgv == null) continue;
                if (koyuTema)
                {
                    dgv.BackgroundColor = Color.FromArgb(30, 41, 59);
                    dgv.GridColor = Color.FromArgb(51, 65, 85);
                    dgv.DefaultCellStyle.BackColor = Color.FromArgb(30, 41, 59);
                    dgv.DefaultCellStyle.ForeColor = Color.White;
                    dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(38, 50, 68);
                    dgv.AlternatingRowsDefaultCellStyle.ForeColor = Color.White;
                }
                else
                {
                    dgv.BackgroundColor = Color.White;
                    dgv.GridColor = Color.FromArgb(226, 232, 240);
                    dgv.DefaultCellStyle.BackColor = Color.White;
                    dgv.DefaultCellStyle.ForeColor = Color.FromArgb(15, 23, 42);
                    dgv.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
                    dgv.AlternatingRowsDefaultCellStyle.ForeColor = Color.FromArgb(15, 23, 42);
                }
            }
        }

        // =========================================================================
        // 1. SAYFA: SERVİS & PARÇA GARANTİ TAKİBİ
        // =========================================================================
        private void ServisSekmesiniKur()
        {
            TableLayoutPanel anaDuzen = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(6)
            };
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Absolute, 236F));
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            MaterialCard ustKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 6), Padding = new Padding(8, 10, 8, 8) };
            MaterialCard altKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 2), Padding = new Padding(8) };

            TableLayoutPanel tlpForm = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 3
            };
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 21F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 23F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 23F));
            tlpForm.RowStyles.Add(new RowStyle(SizeType.Percent, 33.3F));
            tlpForm.RowStyles.Add(new RowStyle(SizeType.Percent, 33.3F));
            tlpForm.RowStyles.Add(new RowStyle(SizeType.Percent, 33.3F));

            // 1. SATIR
            TableLayoutPanel tlpPlaka = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
            tlpPlaka.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 78F));
            tlpPlaka.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));

            cmbServisTir = new MaterialComboBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 2, 2) };
            btnHizliPlakaEkle = new MaterialButton { Dock = DockStyle.Fill, Text = "+", Margin = new Padding(2, 6, 4, 6) };
            btnHizliPlakaEkle.Click += (s, e) => HizliPlakaEklePenceresiAc();

            tlpPlaka.Controls.Add(cmbServisTir, 0, 0);
            tlpPlaka.Controls.Add(btnHizliPlakaEkle, 1, 0);

            txtMusteriSorunu = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtSokulenParca = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            cmbServisDurum = new MaterialComboBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            cmbServisDurum.Items.AddRange(new object[] { "Beklemede", "Tamirde", "Teslim Edildi" });
            cmbServisDurum.SelectedIndex = 0;

            tlpForm.Controls.Add(tlpPlaka, 0, 0);
            tlpForm.Controls.Add(txtMusteriSorunu, 1, 0);
            tlpForm.Controls.Add(txtSokulenParca, 2, 0);
            tlpForm.Controls.Add(cmbServisDurum, 3, 0);

            // 2. SATIR
            txtServisUsta = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2), Text = aktifKullaniciAd.Split('(')[0].Trim() };
            cmbServisIslem = new MaterialComboBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtTakilanMarka = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtTakilanSeriNo = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };

            tlpForm.Controls.Add(txtServisUsta, 0, 1);
            tlpForm.Controls.Add(cmbServisIslem, 1, 1);
            tlpForm.Controls.Add(txtTakilanMarka, 2, 1);
            tlpForm.Controls.Add(txtTakilanSeriNo, 3, 1);

            // 3. SATIR
            txtListeFiyat = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };

            TableLayoutPanel tlpFiyat = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = new Padding(0) };
            tlpFiyat.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 46F));
            tlpFiyat.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 54F));
            txtIskonto = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 3, 2), Text = "0", Enabled = YetkiliMi };
            txtNetTutar = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 2, 4, 2) };
            tlpFiyat.Controls.Add(txtIskonto, 0, 0);
            tlpFiyat.Controls.Add(txtNetTutar, 1, 0);

            TableLayoutPanel tlpButonlar = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 1, Margin = new Padding(0, 6, 0, 0) };
            tlpButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 27F));
            tlpButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 23F));
            tlpButonlar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            btnServisEkle = new MaterialButton { Dock = DockStyle.Fill, Margin = new Padding(3, 2, 3, 2) };
            btnServisGuncelle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Margin = new Padding(3, 2, 3, 2) };
            btnServisSil = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Enabled = YetkiliMi, Margin = new Padding(3, 2, 3, 2) };
            btnServisTemizle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Text, Margin = new Padding(3, 2, 3, 2) };

            tlpButonlar.Controls.Add(btnServisEkle, 0, 0);
            tlpButonlar.Controls.Add(btnServisGuncelle, 1, 0);
            tlpButonlar.Controls.Add(btnServisSil, 2, 0);
            tlpButonlar.Controls.Add(btnServisTemizle, 3, 0);

            tlpForm.Controls.Add(txtListeFiyat, 0, 2);
            tlpForm.Controls.Add(tlpFiyat, 1, 2);
            tlpForm.Controls.Add(tlpButonlar, 2, 2);
            tlpForm.SetColumnSpan(tlpButonlar, 2);

            cmbServisIslem.SelectedIndexChanged += (s, e) =>
            {
                if (cmbServisIslem.SelectedItem is DataRowView row)
                {
                    fiyatGuncelleniyor = true;
                    txtListeFiyat.Text = row["BirimFiyat"].ToString();
                    fiyatGuncelleniyor = false;
                    IskontoHesapla();
                }
            };
            txtListeFiyat.TextChanged += (s, e) => { if (!fiyatGuncelleniyor) IskontoHesapla(); };
            txtIskonto.TextChanged += (s, e) => { if (!fiyatGuncelleniyor) IskontoHesapla(); };

            btnServisEkle.Click += BtnServisEkle_Click;
            btnServisGuncelle.Click += BtnServisGuncelle_Click;
            btnServisSil.Click += BtnServisSil_Click;
            btnServisTemizle.Click += (s, e) =>
            {
                seciliServisId = -1;
                txtMusteriSorunu.Clear();
                txtSokulenParca.Clear();
                txtTakilanMarka.Clear();
                txtTakilanSeriNo.Clear();
                txtIskonto.Text = "0";
                IskontoHesapla();
            };

            ustKart.Controls.Add(tlpForm);

            txtServisAra = new MaterialTextBox { Dock = DockStyle.Top, Margin = new Padding(0, 0, 0, 6) };
            txtServisAra.TextChanged += (s, e) =>
            {
                if (dtServisCache != null)
                {
                    string ara = txtServisAra.Text.Replace("'", "''");
                    dtServisCache.DefaultView.RowFilter =
                        $"Convert([Plaka], 'System.String') LIKE '%{ara}%' OR " +
                        $"Convert([Takilan_Seri_No], 'System.String') LIKE '%{ara}%' OR " +
                        $"Convert([Takilan_Marka], 'System.String') LIKE '%{ara}%'";
                }
            };

            dgvServis = TabloOlustur();
            dgvServis.CellClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var row = dgvServis.Rows[e.RowIndex];
                seciliServisId = Convert.ToInt32(row.Cells[0].Value);
                cmbServisTir.Text = row.Cells[1].Value?.ToString();
                txtMusteriSorunu.Text = row.Cells[2].Value?.ToString();
                txtSokulenParca.Text = row.Cells[3].Value?.ToString();

                string islemAdi = row.Cells[4].Value?.ToString();
                for (int i = 0; i < cmbServisIslem.Items.Count; i++)
                {
                    if (cmbServisIslem.Items[i] is DataRowView drv && drv["IslemAdi"].ToString() == islemAdi)
                    {
                        cmbServisIslem.SelectedIndex = i;
                        break;
                    }
                }

                txtTakilanMarka.Text = row.Cells[5].Value?.ToString();
                txtTakilanSeriNo.Text = row.Cells[6].Value?.ToString();
                txtServisUsta.Text = row.Cells[7].Value?.ToString();

                fiyatGuncelleniyor = true;
                txtListeFiyat.Text = row.Cells[8].Value?.ToString();
                txtIskonto.Text = row.Cells[9].Value?.ToString();
                txtNetTutar.Text = row.Cells[10].Value?.ToString();
                fiyatGuncelleniyor = false;

                cmbServisDurum.Text = row.Cells[11].Value?.ToString();
            };

            altKart.Controls.Add(dgvServis);
            altKart.Controls.Add(txtServisAra);

            anaDuzen.Controls.Add(ustKart, 0, 0);
            anaDuzen.Controls.Add(altKart, 0, 1);
            pnlSayfaServis.Controls.Add(anaDuzen);
        }

        private void HizliPlakaEklePenceresiAc()
        {
            Form popup = new Form
            {
                Text = "Hızlı Plaka / Tır Ekle",
                Size = new Size(380, 320),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            ComboBox cmbMus = new ComboBox { Location = new Point(25, 25), Width = 310, DropDownStyle = ComboBoxStyle.DropDownList };
            cmbMus.DataSource = Veritabani.VeriGetir("SELECT Id, FirmaAdi FROM Musteriler ORDER BY FirmaAdi");
            cmbMus.DisplayMember = "FirmaAdi";
            cmbMus.ValueMember = "Id";

            ComboBox cmbMrk = new ComboBox { Location = new Point(25, 65), Width = 310, DropDownStyle = ComboBoxStyle.DropDownList };
            cmbMrk.DataSource = Veritabani.VeriGetir("SELECT Id, MarkaAdi FROM TirMarkalari");
            cmbMrk.DisplayMember = "MarkaAdi";
            cmbMrk.ValueMember = "Id";

            TextBox txtPlk = new TextBox { Location = new Point(25, 105), Width = 310, PlaceholderText = "Plaka Girin (Örn: 33 RAY 001)" };
            TextBox txtMdl = new TextBox { Location = new Point(25, 145), Width = 310, PlaceholderText = "Model (Örn: Scania R500)" };

            Button btnKaydet = new Button
            {
                Text = "PLAKAYI KAYDET",
                Location = new Point(25, 195),
                Size = new Size(310, 42),
                BackColor = RenkSidebar,
                ForeColor = RenkVurgu,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };
            btnKaydet.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtPlk.Text))
                {
                    MessageBox.Show("Lütfen plaka yazın!", "RAY OTOMOTİV");
                    return;
                }
                string yeniPlaka = txtPlk.Text.Trim().ToUpper();
                Veritabani.KomutCalistir(
                    "INSERT INTO Tirlar (MusteriId, MarkaId, Plaka, Model, Kilometre, FotoYolu) VALUES (@m, @mk, @p, @md, 0, '')",
                    new[] {
                        new SQLiteParameter("@m", cmbMus.SelectedValue),
                        new SQLiteParameter("@mk", cmbMrk.SelectedValue),
                        new SQLiteParameter("@p", yeniPlaka),
                        new SQLiteParameter("@md", string.IsNullOrWhiteSpace(txtMdl.Text) ? "Çekici" : txtMdl.Text.Trim())
                    });
                VerileriYukle();
                cmbServisTir.Text = yeniPlaka;
                popup.Close();
            };

            popup.Controls.AddRange(new Control[] { cmbMus, cmbMrk, txtPlk, txtMdl, btnKaydet });
            popup.ShowDialog();
        }

        private void IskontoHesapla()
        {
            decimal.TryParse(txtListeFiyat.Text, out decimal listeFiyat);
            decimal.TryParse(txtIskonto.Text, out decimal iskonto);
            if (iskonto < 0) iskonto = 0;
            if (iskonto > 100) iskonto = 100;

            decimal net = listeFiyat - (listeFiyat * iskonto / 100m);
            txtNetTutar.Text = net.ToString("0.##");
        }

        private void BtnServisEkle_Click(object sender, EventArgs e)
        {
            if (cmbServisTir.SelectedValue == null || cmbServisIslem.SelectedValue == null || string.IsNullOrWhiteSpace(txtServisUsta.Text))
            { MessageBox.Show(DilYoneticisi.Cevir("MsgBosAlan"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

            decimal.TryParse(txtListeFiyat.Text, out decimal liste);
            decimal.TryParse(txtIskonto.Text, out decimal iskonto);
            decimal.TryParse(txtNetTutar.Text, out decimal net);

            Veritabani.KomutCalistir(
                @"INSERT INTO ServisEmirleri (TirId, IslemId, MusteriSorunu, SokulenParca, TakilanMarka, TakilanSeriNo, UstaAdi, ListeFiyati, IskontoOrani, NetTutar, Durum, GirisTarihi)
                  VALUES (@tir, @isl, @sorun, @sok, @tm, @tsn, @usta, @lf, @isk, @net, @dur, @tar)",
                new[] {
                    new SQLiteParameter("@tir", cmbServisTir.SelectedValue),
                    new SQLiteParameter("@isl", cmbServisIslem.SelectedValue),
                    new SQLiteParameter("@sorun", txtMusteriSorunu.Text.Trim()),
                    new SQLiteParameter("@sok", txtSokulenParca.Text.Trim()),
                    new SQLiteParameter("@tm", txtTakilanMarka.Text.Trim().ToUpper()),
                    new SQLiteParameter("@tsn", txtTakilanSeriNo.Text.Trim().ToUpper()),
                    new SQLiteParameter("@usta", txtServisUsta.Text),
                    new SQLiteParameter("@lf", liste),
                    new SQLiteParameter("@isk", iskonto),
                    new SQLiteParameter("@net", net),
                    new SQLiteParameter("@dur", cmbServisDurum.Text),
                    new SQLiteParameter("@tar", DateTime.Now.ToString("yyyy-MM-dd"))
                });
            VerileriYukle();
            MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void BtnServisGuncelle_Click(object sender, EventArgs e)
        {
            if (seciliServisId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

            decimal.TryParse(txtListeFiyat.Text, out decimal liste);
            decimal.TryParse(txtIskonto.Text, out decimal iskonto);
            decimal.TryParse(txtNetTutar.Text, out decimal net);

            Veritabani.KomutCalistir(
                @"UPDATE ServisEmirleri SET TirId=@tir, IslemId=@isl, MusteriSorunu=@sorun, SokulenParca=@sok, TakilanMarka=@tm, TakilanSeriNo=@tsn,
                  UstaAdi=@usta, ListeFiyati=@lf, IskontoOrani=@isk, NetTutar=@net, Durum=@dur WHERE Id=@id",
                new[] {
                    new SQLiteParameter("@tir", cmbServisTir.SelectedValue),
                    new SQLiteParameter("@isl", cmbServisIslem.SelectedValue),
                    new SQLiteParameter("@sorun", txtMusteriSorunu.Text.Trim()),
                    new SQLiteParameter("@sok", txtSokulenParca.Text.Trim()),
                    new SQLiteParameter("@tm", txtTakilanMarka.Text.Trim().ToUpper()),
                    new SQLiteParameter("@tsn", txtTakilanSeriNo.Text.Trim().ToUpper()),
                    new SQLiteParameter("@usta", txtServisUsta.Text),
                    new SQLiteParameter("@lf", liste),
                    new SQLiteParameter("@isk", iskonto),
                    new SQLiteParameter("@net", net),
                    new SQLiteParameter("@dur", cmbServisDurum.Text),
                    new SQLiteParameter("@id", seciliServisId)
                });
            VerileriYukle();
            MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void BtnServisSil_Click(object sender, EventArgs e)
        {
            if (seciliServisId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (MessageBox.Show(DilYoneticisi.Cevir("MsgSilOnay"), "RAY OTOMOTİV", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                Veritabani.KomutCalistir("DELETE FROM ServisEmirleri WHERE Id=@id", new[] { new SQLiteParameter("@id", seciliServisId) });
                seciliServisId = -1;
                VerileriYukle();
            }
        }

        // =========================================================================
        // 2. SAYFA: MÜŞTERİLER
        // =========================================================================
        private void MusteriSekmesiniKur()
        {
            TableLayoutPanel anaDuzen = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(6) };
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Absolute, 148F));
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            MaterialCard ustKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 6), Padding = new Padding(8, 10, 8, 8) };
            MaterialCard altKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 2), Padding = new Padding(8) };

            TableLayoutPanel tlpForm = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 2 };
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 26F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
            tlpForm.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
            tlpForm.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            tlpForm.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));

            txtMusFirma = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtMusYetkili = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtMusTel = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtMusSehir = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };

            tlpForm.Controls.Add(txtMusFirma, 0, 0);
            tlpForm.Controls.Add(txtMusYetkili, 1, 0);
            tlpForm.Controls.Add(txtMusTel, 2, 0);
            tlpForm.Controls.Add(txtMusSehir, 3, 0);

            TableLayoutPanel tlpBtn = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 1, Margin = new Padding(0, 6, 0, 0) };
            tlpBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tlpBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            btnMusEkle = new MaterialButton { Dock = DockStyle.Fill, Margin = new Padding(3) };
            btnMusGuncelle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Margin = new Padding(3) };
            btnMusSil = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Enabled = YetkiliMi, Margin = new Padding(3) };
            btnMusTemizle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Text, Margin = new Padding(3) };

            tlpBtn.Controls.Add(btnMusEkle, 0, 0);
            tlpBtn.Controls.Add(btnMusGuncelle, 1, 0);
            tlpBtn.Controls.Add(btnMusSil, 2, 0);
            tlpBtn.Controls.Add(btnMusTemizle, 3, 0);

            tlpForm.Controls.Add(tlpBtn, 0, 1);
            tlpForm.SetColumnSpan(tlpBtn, 2);

            btnMusEkle.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtMusFirma.Text) || string.IsNullOrWhiteSpace(txtMusYetkili.Text))
                { MessageBox.Show(DilYoneticisi.Cevir("MsgBosAlan"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                Veritabani.KomutCalistir("INSERT INTO Musteriler (FirmaAdi, YetkiliKisi, Telefon, Sehir) VALUES (@f, @y, @t, @s)", new[] {
                    new SQLiteParameter("@f", txtMusFirma.Text), new SQLiteParameter("@y", txtMusYetkili.Text),
                    new SQLiteParameter("@t", txtMusTel.Text), new SQLiteParameter("@s", txtMusSehir.Text)
                });
                VerileriYukle();
                MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            btnMusGuncelle.Click += (s, e) =>
            {
                if (seciliMusteriId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                Veritabani.KomutCalistir("UPDATE Musteriler SET FirmaAdi=@f, YetkiliKisi=@y, Telefon=@t, Sehir=@s WHERE Id=@id", new[] {
                    new SQLiteParameter("@f", txtMusFirma.Text), new SQLiteParameter("@y", txtMusYetkili.Text),
                    new SQLiteParameter("@t", txtMusTel.Text), new SQLiteParameter("@s", txtMusSehir.Text),
                    new SQLiteParameter("@id", seciliMusteriId)
                });
                VerileriYukle();
                MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            btnMusSil.Click += (s, e) =>
            {
                if (seciliMusteriId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                if (MessageBox.Show(DilYoneticisi.Cevir("MsgSilOnay"), "RAY OTOMOTİV", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    Veritabani.KomutCalistir("DELETE FROM Musteriler WHERE Id=@id", new[] { new SQLiteParameter("@id", seciliMusteriId) });
                    seciliMusteriId = -1;
                    VerileriYukle();
                }
            };

            btnMusTemizle.Click += (s, e) => { seciliMusteriId = -1; txtMusFirma.Clear(); txtMusYetkili.Clear(); txtMusTel.Clear(); txtMusSehir.Clear(); };

            ustKart.Controls.Add(tlpForm);

            txtMusAra = new MaterialTextBox { Dock = DockStyle.Top, Margin = new Padding(0, 0, 0, 6) };
            txtMusAra.TextChanged += (s, e) =>
            {
                if (dtMusteriCache != null)
                {
                    string ara = txtMusAra.Text.Replace("'", "''");
                    dtMusteriCache.DefaultView.RowFilter = $"Convert([Firma], 'System.String') LIKE '%{ara}%' OR Convert([Yetkili], 'System.String') LIKE '%{ara}%'";
                }
            };

            dgvMusteri = TabloOlustur();
            dgvMusteri.CellClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var row = dgvMusteri.Rows[e.RowIndex];
                seciliMusteriId = Convert.ToInt32(row.Cells[0].Value);
                txtMusFirma.Text = row.Cells[1].Value?.ToString();
                txtMusYetkili.Text = row.Cells[2].Value?.ToString();
                txtMusTel.Text = row.Cells[3].Value?.ToString();
                txtMusSehir.Text = row.Cells[4].Value?.ToString();
            };

            altKart.Controls.Add(dgvMusteri);
            altKart.Controls.Add(txtMusAra);

            anaDuzen.Controls.Add(ustKart, 0, 0);
            anaDuzen.Controls.Add(altKart, 0, 1);
            pnlSayfaMusteri.Controls.Add(anaDuzen);
        }

        // =========================================================================
        // 3. SAYFA: TIRLAR & ARAÇ FOTOĞRAFI
        // =========================================================================
        private void TirSekmesiniKur()
        {
            TableLayoutPanel anaDuzen = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(6) };
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Absolute, 168F));
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            MaterialCard ustKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 6), Padding = new Padding(8, 10, 8, 8) };
            MaterialCard altKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 2), Padding = new Padding(8) };

            TableLayoutPanel tlpTirUst = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            tlpTirUst.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 81F));
            tlpTirUst.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 19F));

            TableLayoutPanel tlpTirSol = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 2 };
            tlpTirSol.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            tlpTirSol.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 24F));
            tlpTirSol.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 23F));
            tlpTirSol.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 23F));
            tlpTirSol.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            tlpTirSol.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));

            cmbTirMusteri = new MaterialComboBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            cmbTirMarka = new MaterialComboBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtTirPlaka = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };
            txtTirModel = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };

            tlpTirSol.Controls.Add(cmbTirMusteri, 0, 0);
            tlpTirSol.Controls.Add(cmbTirMarka, 1, 0);
            tlpTirSol.Controls.Add(txtTirPlaka, 2, 0);
            tlpTirSol.Controls.Add(txtTirModel, 3, 0);

            txtTirKm = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(4, 2, 4, 2) };

            TableLayoutPanel tlpTirBtn = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 1, Margin = new Padding(0, 6, 0, 0) };
            tlpTirBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 26F));
            tlpTirBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 18F));
            tlpTirBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20F));
            tlpTirBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 17F));
            tlpTirBtn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 19F));

            btnTirFotoSec = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Margin = new Padding(2) };
            btnTirEkle = new MaterialButton { Dock = DockStyle.Fill, Margin = new Padding(2) };
            btnTirGuncelle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Margin = new Padding(2) };
            btnTirSil = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Enabled = YetkiliMi, Margin = new Padding(2) };
            btnTirTemizle = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Text, Margin = new Padding(2) };

            tlpTirBtn.Controls.Add(btnTirFotoSec, 0, 0);
            tlpTirBtn.Controls.Add(btnTirEkle, 1, 0);
            tlpTirBtn.Controls.Add(btnTirGuncelle, 2, 0);
            tlpTirBtn.Controls.Add(btnTirSil, 3, 0);
            tlpTirBtn.Controls.Add(btnTirTemizle, 4, 0);

            tlpTirSol.Controls.Add(txtTirKm, 0, 1);
            tlpTirSol.Controls.Add(tlpTirBtn, 1, 1);
            tlpTirSol.SetColumnSpan(tlpTirBtn, 3);

            pbTirFoto = new PictureBox
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(8, 4, 4, 4),
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.FromArgb(241, 245, 249),
                BorderStyle = BorderStyle.FixedSingle
            };
            TirFotografiniGoster("");

            tlpTirUst.Controls.Add(tlpTirSol, 0, 0);
            tlpTirUst.Controls.Add(pbTirFoto, 1, 0);
            ustKart.Controls.Add(tlpTirUst);

            btnTirFotoSec.Click += (s, e) =>
            {
                using (OpenFileDialog ofd = new OpenFileDialog { Filter = "Resim Dosyaları|*.jpg;*.jpeg;*.png;*.bmp" })
                {
                    if (ofd.ShowDialog() == DialogResult.OK)
                    {
                        seciliFotoYolu = ofd.FileName;
                        TirFotografiniGoster(seciliFotoYolu);
                    }
                }
            };

            btnTirEkle.Click += (s, e) =>
            {
                if (cmbTirMusteri.SelectedValue == null || cmbTirMarka.SelectedValue == null || string.IsNullOrWhiteSpace(txtTirPlaka.Text))
                { MessageBox.Show(DilYoneticisi.Cevir("MsgBosAlan"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                int.TryParse(txtTirKm.Text, out int km);
                Veritabani.KomutCalistir("INSERT INTO Tirlar (MusteriId, MarkaId, Plaka, Model, Kilometre, FotoYolu) VALUES (@m, @mk, @p, @md, @k, @f)", new[] {
                    new SQLiteParameter("@m", cmbTirMusteri.SelectedValue), new SQLiteParameter("@mk", cmbTirMarka.SelectedValue),
                    new SQLiteParameter("@p", txtTirPlaka.Text.ToUpper()), new SQLiteParameter("@md", txtTirModel.Text),
                    new SQLiteParameter("@k", km), new SQLiteParameter("@f", seciliFotoYolu)
                });
                VerileriYukle();
                MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            btnTirGuncelle.Click += (s, e) =>
            {
                if (seciliTirId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                int.TryParse(txtTirKm.Text, out int km);
                Veritabani.KomutCalistir("UPDATE Tirlar SET MusteriId=@m, MarkaId=@mk, Plaka=@p, Model=@md, Kilometre=@k, FotoYolu=@f WHERE Id=@id", new[] {
                    new SQLiteParameter("@m", cmbTirMusteri.SelectedValue), new SQLiteParameter("@mk", cmbTirMarka.SelectedValue),
                    new SQLiteParameter("@p", txtTirPlaka.Text.ToUpper()), new SQLiteParameter("@md", txtTirModel.Text),
                    new SQLiteParameter("@k", km), new SQLiteParameter("@f", seciliFotoYolu), new SQLiteParameter("@id", seciliTirId)
                });
                VerileriYukle();
                MessageBox.Show(DilYoneticisi.Cevir("MsgBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            btnTirSil.Click += (s, e) =>
            {
                if (seciliTirId == -1) { MessageBox.Show(DilYoneticisi.Cevir("MsgSecimYap"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                if (MessageBox.Show(DilYoneticisi.Cevir("MsgSilOnay"), "RAY OTOMOTİV", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    Veritabani.KomutCalistir("DELETE FROM Tirlar WHERE Id=@id", new[] { new SQLiteParameter("@id", seciliTirId) });
                    seciliTirId = -1;
                    VerileriYukle();
                }
            };

            btnTirTemizle.Click += (s, e) =>
            {
                seciliTirId = -1;
                txtTirPlaka.Clear();
                txtTirModel.Clear();
                txtTirKm.Clear();
                seciliFotoYolu = "";
                TirFotografiniGoster("");
            };

            txtTirAra = new MaterialTextBox { Dock = DockStyle.Top, Margin = new Padding(0, 0, 0, 6) };
            txtTirAra.TextChanged += (s, e) =>
            {
                if (dtTirCache != null)
                {
                    string ara = txtTirAra.Text.Replace("'", "''");
                    dtTirCache.DefaultView.RowFilter = $"Convert([Plaka], 'System.String') LIKE '%{ara}%' OR Convert([Firma], 'System.String') LIKE '%{ara}%'";
                }
            };

            dgvTir = TabloOlustur();
            dgvTir.CellClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var row = dgvTir.Rows[e.RowIndex];
                seciliTirId = Convert.ToInt32(row.Cells[0].Value);
                cmbTirMusteri.Text = row.Cells[1].Value?.ToString();
                cmbTirMarka.Text = row.Cells[2].Value?.ToString();
                txtTirPlaka.Text = row.Cells[3].Value?.ToString();
                txtTirModel.Text = row.Cells[4].Value?.ToString();
                txtTirKm.Text = row.Cells[5].Value?.ToString();
                seciliFotoYolu = row.Cells[6].Value?.ToString() ?? "";
                TirFotografiniGoster(seciliFotoYolu);
            };

            altKart.Controls.Add(dgvTir);
            altKart.Controls.Add(txtTirAra);

            anaDuzen.Controls.Add(ustKart, 0, 0);
            anaDuzen.Controls.Add(altKart, 0, 1);
            pnlSayfaTir.Controls.Add(anaDuzen);
        }

        private void TirFotografiniGoster(string dosyaYolu)
        {
            if (!string.IsNullOrEmpty(dosyaYolu) && File.Exists(dosyaYolu))
            {
                using (var fs = new FileStream(dosyaYolu, FileMode.Open, FileAccess.Read))
                {
                    pbTirFoto.Image = Image.FromStream(fs);
                }
            }
            else
            {
                Bitmap bmp = new Bitmap(200, 130);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.FromArgb(241, 245, 249));
                    using (Font f = new Font("Segoe UI", 9F, FontStyle.Bold))
                    using (Brush b = new SolidBrush(Color.FromArgb(71, 85, 105)))
                    {
                        g.DrawString("🚛 Araç Fotoğrafı\n  (Fotoğraf Seçin)", f, b, new PointF(28, 44));
                    }
                }
                pbTirFoto.Image = bmp;
            }
        }

        // =========================================================================
        // 4. SAYFA: MARKA KAMPANYALARI & BAKIM FİYATLARI
        // =========================================================================
        private void MarkaVeKatalogSekmesiniKur()
        {
            TableLayoutPanel tlp = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Padding = new Padding(6) };
            tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            tlp.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            MaterialCard solKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(4), Padding = new Padding(10) };
            TableLayoutPanel tlpSol = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
            tlpSol.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
            tlpSol.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            tlpSol.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblSolBaslik = new Label
            {
                Text = "🚛  ANLAŞMALI TIR MARKALARI & KAMPANYALAR",
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Dock = DockStyle.Fill
            };

            TableLayoutPanel tlpSolGiris = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            tlpSolGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 75F));
            tlpSolGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

            txtMarkaKampanya = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(2), Enabled = YetkiliMi };
            btnKampanyaGuncelle = new MaterialButton { Dock = DockStyle.Fill, Text = "GÜNCELLE", Margin = new Padding(4, 6, 2, 6), Enabled = YetkiliMi };
            btnKampanyaGuncelle.Click += (s, e) =>
            {
                if (seciliMarkaId == -1) { MessageBox.Show("Listeden bir marka seçin!", "RAY OTOMOTİV"); return; }
                Veritabani.KomutCalistir("UPDATE TirMarkalari SET KampanyaNotu=@k WHERE Id=@id", new[] {
                    new SQLiteParameter("@k", txtMarkaKampanya.Text),
                    new SQLiteParameter("@id", seciliMarkaId)
                });
                VerileriYukle();
                MessageBox.Show("Marka kampanyası güncellendi!", "RAY OTOMOTİV");
            };
            tlpSolGiris.Controls.Add(txtMarkaKampanya, 0, 0);
            tlpSolGiris.Controls.Add(btnKampanyaGuncelle, 1, 0);

            dgvMarkalar = TabloOlustur();
            dgvMarkalar.CellClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var row = dgvMarkalar.Rows[e.RowIndex];
                seciliMarkaId = Convert.ToInt32(row.Cells[0].Value);
                txtMarkaKampanya.Text = row.Cells[3].Value?.ToString();
            };

            tlpSol.Controls.Add(lblSolBaslik, 0, 0);
            tlpSol.Controls.Add(tlpSolGiris, 0, 1);
            tlpSol.Controls.Add(dgvMarkalar, 0, 2);
            solKart.Controls.Add(tlpSol);

            MaterialCard sagKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(4), Padding = new Padding(10) };
            TableLayoutPanel tlpSag = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
            tlpSag.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
            tlpSag.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            tlpSag.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label lblSagBaslik = new Label
            {
                Text = "🔧  STANDART BAKIM & FİYAT KATALOĞU",
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(217, 119, 6),
                Dock = DockStyle.Fill
            };

            TableLayoutPanel tlpSagGiris = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 1 };
            tlpSagGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            tlpSagGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 22F));
            tlpSagGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 14F));
            tlpSagGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 14F));

            txtKatIslemAdi = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(2), Enabled = YetkiliMi };
            txtKatFiyat = new MaterialTextBox { Dock = DockStyle.Fill, Margin = new Padding(2), Enabled = YetkiliMi };
            btnKatEkle = new MaterialButton { Dock = DockStyle.Fill, Margin = new Padding(2, 6, 2, 6), Enabled = YetkiliMi };
            btnKatSil = new MaterialButton { Dock = DockStyle.Fill, Type = MaterialButton.MaterialButtonType.Outlined, Margin = new Padding(2, 6, 2, 6), Enabled = YetkiliMi };

            btnKatEkle.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtKatIslemAdi.Text)) return;
                decimal.TryParse(txtKatFiyat.Text, out decimal fiyat);
                Veritabani.KomutCalistir("INSERT INTO BakimKatalogu (IslemAdi, BirimFiyat) VALUES (@a, @f)", new[] {
                    new SQLiteParameter("@a", txtKatIslemAdi.Text), new SQLiteParameter("@f", fiyat)
                });
                txtKatIslemAdi.Clear(); txtKatFiyat.Clear();
                VerileriYukle();
            };

            btnKatSil.Click += (s, e) =>
            {
                if (seciliKatalogId == -1) return;
                Veritabani.KomutCalistir("DELETE FROM BakimKatalogu WHERE Id=@id", new[] { new SQLiteParameter("@id", seciliKatalogId) });
                seciliKatalogId = -1;
                VerileriYukle();
            };

            tlpSagGiris.Controls.Add(txtKatIslemAdi, 0, 0);
            tlpSagGiris.Controls.Add(txtKatFiyat, 1, 0);
            tlpSagGiris.Controls.Add(btnKatEkle, 2, 0);
            tlpSagGiris.Controls.Add(btnKatSil, 3, 0);

            dgvKatalog = TabloOlustur();
            dgvKatalog.CellClick += (s, e) =>
            {
                if (e.RowIndex >= 0) seciliKatalogId = Convert.ToInt32(dgvKatalog.Rows[e.RowIndex].Cells[0].Value);
            };

            tlpSag.Controls.Add(lblSagBaslik, 0, 0);
            tlpSag.Controls.Add(tlpSagGiris, 0, 1);
            tlpSag.Controls.Add(dgvKatalog, 0, 2);
            sagKart.Controls.Add(tlpSag);

            tlp.Controls.Add(solKart, 0, 0);
            tlp.Controls.Add(sagKart, 1, 0);
            pnlSayfaMarka.Controls.Add(tlp);
        }

        // =========================================================================
        // 5. SAYFA: RAPOR & EXCEL
        // =========================================================================
        private void RaporSekmesiniKur()
        {
            TableLayoutPanel anaDuzen = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(6) };
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Absolute, 92F));
            anaDuzen.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            MaterialCard ustKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 6), Padding = new Padding(8) };
            MaterialCard altKart = new MaterialCard { Dock = DockStyle.Fill, Margin = new Padding(2, 2, 2, 2), Padding = new Padding(8) };

            dtpBaslangic = new DateTimePicker { Location = new Point(12, 14), Width = 140, Format = DateTimePickerFormat.Short, Value = DateTime.Now.AddMonths(-1) };
            dtpBitis = new DateTimePicker { Location = new Point(162, 14), Width = 140, Format = DateTimePickerFormat.Short, Value = DateTime.Now };

            btnRaporFiltrele = new MaterialButton { Location = new Point(315, 10), Width = 130 };
            btnRaporTumu = new MaterialButton { Location = new Point(455, 10), Width = 120, Type = MaterialButton.MaterialButtonType.Outlined };
            btnExcelAktar = new MaterialButton
            {
                Dock = DockStyle.Right,
                Width = 210,
                Enabled = YetkiliMi
            };

            lblOzetIslem = new Label { Location = new Point(12, 52), AutoSize = true, Font = new Font("Segoe UI", 9.5F, FontStyle.Bold) };
            lblOzetCiro = new Label { Location = new Point(315, 52), AutoSize = true, Font = new Font("Segoe UI", 9.5F, FontStyle.Bold), ForeColor = Color.FromArgb(217, 119, 6) };

            btnRaporFiltrele.Click += (s, e) => RaporYukle(true);
            btnRaporTumu.Click += (s, e) => RaporYukle(false);
            btnExcelAktar.Click += BtnExcelAktar_Click;

            ustKart.Controls.AddRange(new Control[] { dtpBaslangic, dtpBitis, btnRaporFiltrele, btnRaporTumu, btnExcelAktar, lblOzetIslem, lblOzetCiro });

            dgvRapor = TabloOlustur();
            altKart.Controls.Add(dgvRapor);

            anaDuzen.Controls.Add(ustKart, 0, 0);
            anaDuzen.Controls.Add(altKart, 0, 1);
            pnlSayfaRapor.Controls.Add(anaDuzen);
        }

        private void RaporYukle(bool tarihFiltreli)
        {
            string sorgu = @"
                SELECT s.Id AS [No], s.GirisTarihi AS [Tarih], m.FirmaAdi AS [Musteri], t.Plaka AS [Plaka],
                       s.MusteriSorunu AS [Musteri_Sorunu], s.SokulenParca AS [Sokulen_Parca],
                       b.IslemAdi AS [Yapilan_Islem], s.TakilanMarka AS [Takilan_Marka], s.TakilanSeriNo AS [Takilan_Seri_No],
                       s.NetTutar AS [Net_Tutar], s.Durum AS [Durum]
                FROM ServisEmirleri s
                JOIN Tirlar t ON s.TirId = t.Id
                JOIN Musteriler m ON t.MusteriId = m.Id
                JOIN BakimKatalogu b ON s.IslemId = b.Id";

            DataTable dt = tarihFiltreli
                ? Veritabani.VeriGetir(sorgu + " WHERE s.GirisTarihi BETWEEN @bas AND @bit ORDER BY s.Id DESC", new[] {
                    new SQLiteParameter("@bas", dtpBaslangic.Value.ToString("yyyy-MM-dd")),
                    new SQLiteParameter("@bit", dtpBitis.Value.ToString("yyyy-MM-dd"))
                })
                : Veritabani.VeriGetir(sorgu + " ORDER BY s.Id DESC");

            dgvRapor.DataSource = dt;

            decimal toplamNet = 0;
            foreach (DataRow row in dt.Rows)
                toplamNet += Convert.ToDecimal(row["Net_Tutar"]);

            lblOzetIslem.Text = DilYoneticisi.AktifDil == "TR" ? $"Toplam Kayıt: {dt.Rows.Count}" : $"Total Records: {dt.Rows.Count}";

            if (YetkiliMi)
                lblOzetCiro.Text = DilYoneticisi.AktifDil == "TR" ? $"RAY OTOMOTİV Net Ciro: {toplamNet:N2} TL" : $"RAY AUTOMOTIVE Net Revenue: {toplamNet:N2} TL";
            else
                lblOzetCiro.Text = "🔒 Ciro Bilgisi Sadece Yetkililere Görünür";
        }

        private void BtnExcelAktar_Click(object sender, EventArgs e)
        {
            if (dgvRapor.DataSource is DataTable dt && dt.Rows.Count > 0)
            {
                using (SaveFileDialog sfd = new SaveFileDialog { Filter = "Excel|*.xlsx", FileName = $"RAY_Otomotiv_Garanti_Rapor_{DateTime.Now:yyyyMMdd}.xlsx" })
                {
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        using (var wb = new XLWorkbook())
                        {
                            var ws = wb.Worksheets.Add("RAY Otomotiv");
                            ws.Cell(1, 1).InsertTable(dt);
                            ws.Columns().AdjustToContents();
                            wb.SaveAs(sfd.FileName);
                        }
                        MessageBox.Show(DilYoneticisi.Cevir("MsgExcelBasarili"), "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
        }

        // =========================================================================
        // 6. SAYFA: AYARLAR
        // =========================================================================
        private void AyarlarSekmesiniKur()
        {
            MaterialCard kart = new MaterialCard { Location = new Point(10, 10), Size = new Size(540, 390), Padding = new Padding(14) };

            lblDilBaslik = new Label { Location = new Point(20, 20), AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold) };
            cmbDil = new MaterialComboBox { Location = new Point(20, 46), Width = 480 };
            cmbDil.Items.AddRange(new object[] { "Türkçe (TR)", "English (EN)" });
            cmbDil.SelectedIndex = 0;
            cmbDil.SelectedIndexChanged += (s, e) =>
            {
                DilYoneticisi.AktifDil = cmbDil.SelectedIndex == 0 ? "TR" : "EN";
                VerileriYukle();
                DiliUygula();
            };

            lblTemaBaslik = new Label { Location = new Point(20, 114), AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold) };
            cmbTema = new MaterialComboBox { Location = new Point(20, 140), Width = 480 };
            cmbTema.Items.AddRange(new object[] { "Açık Tema (Light)", "Koyu Tema (Dark)" });
            cmbTema.SelectedIndex = 0;
            cmbTema.SelectedIndexChanged += (s, e) =>
            {
                bool koyu = cmbTema.SelectedIndex == 1;
                materialSkinManager.Theme = koyu ? MaterialSkinManager.Themes.DARK : MaterialSkinManager.Themes.LIGHT;
                TumTabloRenkleriniGuncelle(koyu);
            };

            lblYetkiOzeti = new Label
            {
                Location = new Point(20, 210),
                Size = new Size(480, 90),
                Font = new Font("Segoe UI", 9F),
                Text = YetkiliMi
                    ? "★ Aktif Rol: YETKİLİ YÖNETİCİ\n• Servis işlemlerinde iskonto (%) uygulayabilir.\n• Kayıt silebilir, katalog fiyatlarını ve kampanyaları düzenleyebilir.\n• Toplam ciroyu görebilir ve Excel raporu alabilir."
                    : "🔒 Aktif Rol: SERVİS PERSONELİ\n• Yeni servis, müşteri ve tır kaydı açabilir.\n• İskonto uygulama, kayıt silme ve ciro görüntüleme yetkisi kapalıdır."
            };

            btnOturumKapat = new MaterialButton { Location = new Point(20, 320), Width = 480, Type = MaterialButton.MaterialButtonType.Outlined };
            btnOturumKapat.Click += (s, e) => this.Close();

            kart.Controls.AddRange(new Control[] { lblDilBaslik, cmbDil, lblTemaBaslik, cmbTema, lblYetkiOzeti, btnOturumKapat });
            pnlSayfaAyarlar.Controls.Add(kart);
        }

        // =========================================================================
        // VERİ YÜKLEME & DİL
        // =========================================================================
        private void VerileriYukle()
        {
            bool tr = DilYoneticisi.AktifDil == "TR";

            string sqlMus = tr
                ? @"SELECT m.Id AS [No], m.FirmaAdi AS [Firma], m.YetkiliKisi AS [Yetkili], m.Telefon AS [Telefon], m.Sehir AS [Sehir],
                           IFNULL((SELECT GROUP_CONCAT(Plaka, ', ') FROM Tirlar WHERE MusteriId = m.Id), '-') AS [Plakalar]
                    FROM Musteriler m ORDER BY m.Id DESC"
                : @"SELECT m.Id AS [No], m.FirmaAdi AS [Company], m.YetkiliKisi AS [Contact], m.Telefon AS [Phone], m.Sehir AS [City],
                           IFNULL((SELECT GROUP_CONCAT(Plaka, ', ') FROM Tirlar WHERE MusteriId = m.Id), '-') AS [Plates]
                    FROM Musteriler m ORDER BY m.Id DESC";
            dtMusteriCache = Veritabani.VeriGetir(sqlMus);
            dgvMusteri.DataSource = dtMusteriCache;

            DataTable dtMusCombo = Veritabani.VeriGetir("SELECT Id, FirmaAdi FROM Musteriler ORDER BY FirmaAdi");
            cmbTirMusteri.DataSource = dtMusCombo;
            cmbTirMusteri.DisplayMember = "FirmaAdi";
            cmbTirMusteri.ValueMember = "Id";

            string sqlMarka = tr
                ? "SELECT Id AS [No], MarkaAdi AS [Marka], Mensei AS [Mensei], KampanyaNotu AS [Kampanya] FROM TirMarkalari"
                : "SELECT Id AS [No], MarkaAdi AS [Brand], Mensei AS [Origin], KampanyaNotu AS [Campaign] FROM TirMarkalari";
            dgvMarkalar.DataSource = Veritabani.VeriGetir(sqlMarka);

            DataTable dtMarkaCombo = Veritabani.VeriGetir("SELECT Id, MarkaAdi FROM TirMarkalari");
            cmbTirMarka.DataSource = dtMarkaCombo;
            cmbTirMarka.DisplayMember = "MarkaAdi";
            cmbTirMarka.ValueMember = "Id";

            string sqlKat = tr
                ? "SELECT Id AS [No], IslemAdi AS [Bakim_Islemi], BirimFiyat AS [Fiyat_TL] FROM BakimKatalogu"
                : "SELECT Id AS [No], IslemAdi AS [Service_Name], BirimFiyat AS [Price_TL] FROM BakimKatalogu";
            dgvKatalog.DataSource = Veritabani.VeriGetir(sqlKat);

            DataTable dtKatCombo = Veritabani.VeriGetir("SELECT Id, IslemAdi, BirimFiyat, (IslemAdi || ' — ' || BirimFiyat || ' TL') AS GorunenAd FROM BakimKatalogu");
            cmbServisIslem.DataSource = dtKatCombo;
            cmbServisIslem.DisplayMember = "GorunenAd";
            cmbServisIslem.ValueMember = "Id";

            string sqlTir = tr
                ? @"SELECT t.Id AS [No], m.FirmaAdi AS [Firma], tm.MarkaAdi AS [Marka], t.Plaka AS [Plaka], t.Model AS [Model], t.Kilometre AS [Kilometre], t.FotoYolu AS [Foto_Yolu]
                    FROM Tirlar t JOIN Musteriler m ON t.MusteriId = m.Id JOIN TirMarkalari tm ON t.MarkaId = tm.Id ORDER BY t.Id DESC"
                : @"SELECT t.Id AS [No], m.FirmaAdi AS [Company], tm.MarkaAdi AS [Brand], t.Plaka AS [Plaka], t.Model AS [Model], t.Kilometre AS [Mileage], t.FotoYolu AS [Photo_Path]
                    FROM Tirlar t JOIN Musteriler m ON t.MusteriId = m.Id JOIN TirMarkalari tm ON t.MarkaId = tm.Id ORDER BY t.Id DESC";
            dtTirCache = Veritabani.VeriGetir(sqlTir);
            dgvTir.DataSource = dtTirCache;

            DataTable dtTirCombo = Veritabani.VeriGetir("SELECT Id, Plaka FROM Tirlar ORDER BY Plaka");
            cmbServisTir.DataSource = dtTirCombo;
            cmbServisTir.DisplayMember = "Plaka";
            cmbServisTir.ValueMember = "Id";

            string sqlServis = tr
                ? @"SELECT s.Id AS [No], t.Plaka AS [Plaka], s.MusteriSorunu AS [Musteri_Sorunu], s.SokulenParca AS [Sokulen_Parca],
                           b.IslemAdi AS [Yapilan_Islem], s.TakilanMarka AS [Takilan_Marka], s.TakilanSeriNo AS [Takilan_Seri_No],
                           s.UstaAdi AS [Usta], s.ListeFiyati AS [Liste_Fiyat], s.IskontoOrani AS [Iskonto_Pct], s.NetTutar AS [Net_Tutar], s.Durum AS [Durum]
                    FROM ServisEmirleri s JOIN Tirlar t ON s.TirId = t.Id JOIN BakimKatalogu b ON s.IslemId = b.Id ORDER BY s.Id DESC"
                : @"SELECT s.Id AS [No], t.Plaka AS [Plaka], s.MusteriSorunu AS [Customer_Issue], s.SokulenParca AS [Removed_Part],
                           b.IslemAdi AS [Service], s.TakilanMarka AS [Installed_Brand], s.TakilanSeriNo AS [Installed_Serial],
                           s.UstaAdi AS [Usta], s.ListeFiyati AS [List_Price], s.IskontoOrani AS [Discount_Pct], s.NetTutar AS [Net_Amount], s.Durum AS [Status]
                    FROM ServisEmirleri s JOIN Tirlar t ON s.TirId = t.Id JOIN BakimKatalogu b ON s.IslemId = b.Id ORDER BY s.Id DESC";
            dtServisCache = Veritabani.VeriGetir(sqlServis);
            dgvServis.DataSource = dtServisCache;

            RaporYukle(false);
            KpiGuncelle();

            if (cmbServisIslem.SelectedItem is DataRowView ilkRow)
            {
                fiyatGuncelleniyor = true;
                txtListeFiyat.Text = ilkRow["BirimFiyat"].ToString();
                fiyatGuncelleniyor = false;
                IskontoHesapla();
            }
        }

        private void DiliUygula()
        {
            bool tr = DilYoneticisi.AktifDil == "TR";

            this.Text = DilYoneticisi.Cevir("Baslik");
            lblMarkaAdi.Text = "RAY OTOMOTİV";
            lblMarkaSlogan.Text = tr ? "Ağır Vasıta & Tır Servis ERP" : "Heavy-Duty Truck Service ERP";

            btnNavServis.Text = tr ? "  🔧   Servis & Garanti" : "  🔧   Service & Warranty";
            btnNavMusteri.Text = tr ? "  🏢   Müşteri Firmalar" : "  🏢   Fleet Customers";
            btnNavTir.Text = tr ? "  🚛   Tır Filosu & Foto" : "  🚛   Truck Fleet & Photo";
            btnNavMarka.Text = tr ? "  🏷   Marka & Fiyatlar" : "  🏷   Brands & Pricing";
            btnNavRapor.Text = tr ? "  📊   Rapor & Excel" : "  📊   Reports & Excel";
            btnNavAyarlar.Text = tr ? "  ⚙   Sistem Ayarları" : "  ⚙   System Settings";

            btnServisEkle.Text = btnMusEkle.Text = btnTirEkle.Text = btnKatEkle.Text = DilYoneticisi.Cevir("BtnEkle");
            btnServisGuncelle.Text = btnMusGuncelle.Text = btnTirGuncelle.Text = DilYoneticisi.Cevir("BtnGuncelle");
            btnServisSil.Text = btnMusSil.Text = btnTirSil.Text = btnKatSil.Text = DilYoneticisi.Cevir("BtnSil");
            btnServisTemizle.Text = btnMusTemizle.Text = btnTirTemizle.Text = DilYoneticisi.Cevir("BtnTemizle");
            btnExcelAktar.Text = DilYoneticisi.Cevir("BtnExcel");
            btnRaporFiltrele.Text = DilYoneticisi.Cevir("BtnFiltrele");
            btnRaporTumu.Text = DilYoneticisi.Cevir("BtnTumunuGoster");
            btnOturumKapat.Text = DilYoneticisi.Cevir("BtnCikis");
            btnTirFotoSec.Text = tr ? "📷 FOTOĞRAF SEÇ" : "📷 SELECT PHOTO";

            txtServisAra.Hint = tr ? "Garanti Kontrol: Plaka, Takılan Marka veya Seri No Ara..." : "Warranty Check: Search Plate, Brand or Serial No...";
            txtMusAra.Hint = txtTirAra.Hint = DilYoneticisi.Cevir("LblAra");

            cmbServisTir.Hint = DilYoneticisi.Cevir("LblPlaka");
            txtMusteriSorunu.Hint = tr ? "Müşterideki Sorun (Örn: Yağ filtresi patlak)" : "Customer Issue (e.g. Leaking oil filter)";
            txtSokulenParca.Hint = tr ? "Sökülen Eski Parça (Marka / Seri No)" : "Removed Old Part (Brand / Serial)";
            cmbServisDurum.Hint = DilYoneticisi.Cevir("LblDurum");

            txtServisUsta.Hint = DilYoneticisi.Cevir("LblUsta");
            cmbServisIslem.Hint = DilYoneticisi.Cevir("LblIslem");
            txtTakilanMarka.Hint = tr ? "Bizim Taktığımız Marka (Örn: MANN)" : "Installed Brand (e.g. MANN)";
            txtTakilanSeriNo.Hint = tr ? "Bizim Taktığımız Seri No" : "Installed Serial No";

            txtListeFiyat.Hint = DilYoneticisi.Cevir("LblListeFiyat");
            txtIskonto.Hint = DilYoneticisi.Cevir("LblIskonto");
            txtNetTutar.Hint = DilYoneticisi.Cevir("LblNetTutar");

            txtMusFirma.Hint = DilYoneticisi.Cevir("LblFirma");
            txtMusYetkili.Hint = DilYoneticisi.Cevir("LblYetkili");
            txtMusTel.Hint = DilYoneticisi.Cevir("LblTelefon");
            txtMusSehir.Hint = DilYoneticisi.Cevir("LblSehir");

            cmbTirMusteri.Hint = DilYoneticisi.Cevir("LblMusteriSec");
            cmbTirMarka.Hint = DilYoneticisi.Cevir("LblMarkaSec");
            txtTirPlaka.Hint = DilYoneticisi.Cevir("LblPlaka");
            txtTirModel.Hint = DilYoneticisi.Cevir("LblModel");
            txtTirKm.Hint = DilYoneticisi.Cevir("LblKm");

            txtKatIslemAdi.Hint = DilYoneticisi.Cevir("LblKatAdi");
            txtKatFiyat.Hint = DilYoneticisi.Cevir("LblKatFiyat");

            lblDilBaslik.Text = DilYoneticisi.Cevir("LblDilSec");
            lblTemaBaslik.Text = DilYoneticisi.Cevir("LblTemaSec");
        }
    }
}