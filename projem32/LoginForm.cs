using System;
using System.Data;
using System.Data.SQLite;
using System.Drawing;
using System.Windows.Forms;
using MaterialSkin;
using MaterialSkin.Controls;

namespace projem32
{
    public class LoginForm : MaterialForm
    {
        private MaterialTextBox txtKullanici, txtSifre;
        private MaterialButton btnGiris;

        public LoginForm()
        {
            Veritabani.Baslat();

            var skinManager = MaterialSkinManager.Instance;
            skinManager.AddFormToManage(this);
            skinManager.Theme = MaterialSkinManager.Themes.LIGHT;
            skinManager.ColorScheme = new ColorScheme(
                Primary.BlueGrey900, Primary.BlueGrey800,
                Primary.BlueGrey500, Accent.DeepOrange700,
                TextShade.WHITE
            );

            this.Text = "RAY OTOMOTİV — Sistem Girişi";
            this.Size = new Size(760, 460);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.MaximizeBox = false;
            this.Sizable = false;

            // SOL PANEL: KURUMSAL MARKA VİTRİNİ
            Panel pnlSol = new Panel
            {
                Location = new Point(0, 64),
                Size = new Size(320, 396),
                BackColor = Color.FromArgb(26, 35, 39)
            };

            Panel pnlTuruncuCizgi = new Panel
            {
                Location = new Point(30, 45),
                Size = new Size(55, 5),
                BackColor = Color.FromArgb(230, 81, 0)
            };

            Label lblMarka = new Label
            {
                Text = "RAY\nOTOMOTİV",
                Font = new Font("Segoe UI", 22F, FontStyle.Bold),
                ForeColor = Color.White,
                Location = new Point(28, 60),
                AutoSize = true
            };

            Label lblAltBaslik = new Label
            {
                Text = "Ağır Vasıta & Tır\nYetkili Servis Otomasyonu",
                Font = new Font("Segoe UI", 10.5F),
                ForeColor = Color.FromArgb(176, 190, 197),
                Location = new Point(30, 150),
                AutoSize = true
            };

            Label lblMarkalar = new Label
            {
                Text = "✓ SCANIA  •  VOLVO\n✓ MERCEDES-BENZ  •  MAN\n✓ DAF  •  FORD TRUCKS\n\n7/24 Yol Yardım & Filo Bakım",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(255, 171, 64),
                Location = new Point(30, 225),
                AutoSize = true
            };

            pnlSol.Controls.AddRange(new Control[] { pnlTuruncuCizgi, lblMarka, lblAltBaslik, lblMarkalar });

            // SAĞ TARAF: GİRİŞ FORMU
            Label lblHosgeldiniz = new Label
            {
                Text = "Personel & Yetkili Girişi",
                Font = new Font("Segoe UI", 15F, FontStyle.Bold),
                ForeColor = Color.FromArgb(38, 50, 56),
                Location = new Point(360, 95),
                AutoSize = true
            };

            Label lblAciklama = new Label
            {
                Text = "Devam etmek için kurumsal hesap bilgilerinizi girin.",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.Gray,
                Location = new Point(362, 128),
                AutoSize = true
            };

            txtKullanici = new MaterialTextBox
            {
                Hint = "Kullanıcı Adı",
                Location = new Point(360, 170),
                Width = 360
            };

            txtSifre = new MaterialTextBox
            {
                Hint = "Şifre",
                Password = true,
                Location = new Point(360, 235),
                Width = 360
            };

            btnGiris = new MaterialButton
            {
                Text = "GÜVENLİ GİRİŞ YAP",
                Location = new Point(360, 305),
                Width = 360
            };
            btnGiris.Click += BtnGiris_Click;
            this.AcceptButton = btnGiris;

            // Alt bilgi kutusu (Demo hesaplar)
            Panel pnlBilgi = new Panel
            {
                Location = new Point(360, 365),
                Size = new Size(360, 52),
                BackColor = Color.FromArgb(245, 247, 248)
            };

            Label lblDemo = new Label
            {
                Text = "★ Yetkili Müdür:  admin  /  1234  (Tam Yetki + İskonto)\n🔒 Servis Ustası:   usta    /  1234  (Standart Yetki)",
                Font = new Font("Segoe UI", 8.5F),
                ForeColor = Color.FromArgb(55, 71, 79),
                Location = new Point(10, 8),
                AutoSize = true
            };
            pnlBilgi.Controls.Add(lblDemo);

            this.Controls.AddRange(new Control[] { pnlSol, lblHosgeldiniz, lblAciklama, txtKullanici, txtSifre, btnGiris, pnlBilgi });
        }

        private void BtnGiris_Click(object sender, EventArgs e)
        {
            string kAdi = txtKullanici.Text.Trim();
            string sifre = txtSifre.Text.Trim();

            if (string.IsNullOrEmpty(kAdi) || string.IsNullOrEmpty(sifre))
            {
                MessageBox.Show("Lütfen kullanıcı adı ve şifreyi girin!", "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            DataTable dt = Veritabani.VeriGetir(
                "SELECT AdSoyad, Rol FROM Kullanicilar WHERE KullaniciAdi=@k AND Sifre=@s",
                new[] {
                    new SQLiteParameter("@k", kAdi),
                    new SQLiteParameter("@s", sifre)
                });

            if (dt.Rows.Count > 0)
            {
                string adSoyad = dt.Rows[0]["AdSoyad"].ToString();
                string rol = dt.Rows[0]["Rol"].ToString();

                this.Hide();
                Form1 anaForm = new Form1(adSoyad, rol);
                anaForm.FormClosed += (s, args) =>
                {
                    txtKullanici.Clear();
                    txtSifre.Clear();
                    this.Show();
                };
                anaForm.Show();
            }
            else
            {
                MessageBox.Show("Hatalı kullanıcı adı veya şifre!", "RAY OTOMOTİV", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}