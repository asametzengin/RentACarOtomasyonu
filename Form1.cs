using System;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;

namespace RentACarOtomasyonu
{
    public partial class Form1 : Form
    {
        private const string ConnectionString = "Server=(localdb)\\MSSQLLocalDB;Database=RentACarDB;Trusted_Connection=True;TrustServerCertificate=True;";
        private TextBox txtKullaniciAdi = new TextBox();
        private TextBox txtSifre = new TextBox();
        private Button btnGiris = new Button();
        private Label lblBaslik = new Label();
        private Label lblUser = new Label();
        private Label lblPass = new Label();
        private Panel pnlCard = new Panel();

        public Form1()
        {
            this.ClientSize = new Size(430, 320);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Text = "Rent A Car Giriş Paneli";
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;

            pnlCard.Size = new Size(380, 260);
            pnlCard.Location = new Point(25, 25);
            pnlCard.BackColor = Color.FromArgb(30, 41, 59);
            pnlCard.BorderStyle = BorderStyle.FixedSingle;

            lblBaslik.Font = new Font("Segoe UI Semibold", 16F, FontStyle.Bold);
            lblBaslik.Location = new Point(20, 18);
            lblBaslik.Size = new Size(340, 34);
            lblBaslik.Text = "RENT A CAR";
            lblBaslik.TextAlign = ContentAlignment.MiddleCenter;

            lblUser.Location = new Point(40, 80);
            lblUser.Size = new Size(100, 20);
            lblUser.Text = "Kullanıcı Adı:";
            lblUser.Font = new Font("Segoe UI", 10F);

            txtKullaniciAdi.Location = new Point(150, 76);
            txtKullaniciAdi.Size = new Size(190, 28);
            txtKullaniciAdi.Padding = new Padding(6);

            lblPass.Location = new Point(40, 125);
            lblPass.Size = new Size(100, 20);
            lblPass.Text = "Şifre:";
            lblPass.Font = new Font("Segoe UI", 10F);

            txtSifre.Location = new Point(150, 121);
            txtSifre.Size = new Size(190, 28);
            txtSifre.UseSystemPasswordChar = true;
            txtSifre.Padding = new Padding(6);

            btnGiris.Location = new Point(150, 175);
            btnGiris.Size = new Size(190, 38);
            btnGiris.Text = "Sisteme Giriş Yap";
            btnGiris.Font = new Font("Segoe UI", 10F, FontStyle.Bold);
            btnGiris.Click += new EventHandler(btnGiris_Click);

            pnlCard.Controls.Add(lblBaslik);
            pnlCard.Controls.Add(lblUser);
            pnlCard.Controls.Add(txtKullaniciAdi);
            pnlCard.Controls.Add(lblPass);
            pnlCard.Controls.Add(txtSifre);
            pnlCard.Controls.Add(btnGiris);

            this.Controls.Add(pnlCard);
            KullanicilariVeRolleriHazirla();
            KaranlikTemayiUygula();
        }

        private void KullanicilariVeRolleriHazirla()
        {
            try
            {
                using var connection = new SqlConnection(ConnectionString);
                connection.Open();

                using var command = new SqlCommand(@"
IF OBJECT_ID(N'dbo.Roller', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Roller (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        RolAdi VARCHAR(50) NOT NULL UNIQUE
    );
END;

IF OBJECT_ID(N'dbo.Kullanicilar', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Kullanicilar (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        KullaniciAdi VARCHAR(50) NOT NULL UNIQUE,
        Sifre VARCHAR(100) NOT NULL,
        AdSoyad VARCHAR(100) NOT NULL,
        RolId INT NOT NULL,
        CONSTRAINT FK_Kullanicilar_Roller FOREIGN KEY (RolId) REFERENCES dbo.Roller(Id)
    );
END;

IF NOT EXISTS(SELECT 1 FROM dbo.Roller WHERE RolAdi = 'Admin')
BEGIN
    INSERT INTO dbo.Roller (RolAdi) VALUES ('Admin');
END;

IF NOT EXISTS(SELECT 1 FROM dbo.Roller WHERE RolAdi = 'Personel')
BEGIN
    INSERT INTO dbo.Roller (RolAdi) VALUES ('Personel');
END;

IF NOT EXISTS(SELECT 1 FROM dbo.Kullanicilar WHERE KullaniciAdi = 'admin')
BEGIN
    INSERT INTO dbo.Kullanicilar (KullaniciAdi, Sifre, AdSoyad, RolId)
    VALUES ('admin', '1234', 'Sistem Yöneticisi', (SELECT Id FROM dbo.Roller WHERE RolAdi = 'Admin'));
END;

IF NOT EXISTS(SELECT 1 FROM dbo.Kullanicilar WHERE KullaniciAdi = 'personel')
BEGIN
    INSERT INTO dbo.Kullanicilar (KullaniciAdi, Sifre, AdSoyad, RolId)
    VALUES ('personel', '1234', 'Personel', (SELECT Id FROM dbo.Roller WHERE RolAdi = 'Personel'));
END;", connection);
                command.ExecuteNonQuery();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Giriş veritabanı hazırlanırken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void KaranlikTemayiUygula()
        {
            this.BackColor = Color.FromArgb(15, 23, 42);
            this.ForeColor = Color.White;

            lblBaslik.ForeColor = Color.White;
            lblUser.ForeColor = Color.FromArgb(226, 232, 240);
            lblPass.ForeColor = Color.FromArgb(226, 232, 240);

            txtKullaniciAdi.BackColor = Color.FromArgb(15, 23, 42);
            txtKullaniciAdi.ForeColor = Color.White;
            txtKullaniciAdi.BorderStyle = BorderStyle.FixedSingle;

            txtSifre.BackColor = Color.FromArgb(15, 23, 42);
            txtSifre.ForeColor = Color.White;
            txtSifre.BorderStyle = BorderStyle.FixedSingle;

            btnGiris.FlatStyle = FlatStyle.Flat;
            btnGiris.FlatAppearance.BorderSize = 0;
            btnGiris.BackColor = Color.FromArgb(16, 185, 129);
            btnGiris.ForeColor = Color.White;
            btnGiris.Cursor = Cursors.Hand;
        }

        private void btnGiris_Click(object? sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtKullaniciAdi.Text) || string.IsNullOrEmpty(txtSifre.Text))
            {
                MessageBox.Show("Lütfen tüm alanları doldurun!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using var connection = new SqlConnection(ConnectionString);
                connection.Open();

                using var command = new SqlCommand(
                    "SELECT K.*, R.RolAdi FROM Kullanicilar K INNER JOIN Roller R ON K.RolId = R.Id WHERE K.KullaniciAdi = @user AND K.Sifre = @pass",
                    connection);
                command.Parameters.AddWithValue("@user", txtKullaniciAdi.Text.Trim());
                command.Parameters.AddWithValue("@pass", txtSifre.Text);

                using var reader = command.ExecuteReader();
                if (reader.Read())
                {
                    var rolAdi = reader["RolAdi"].ToString();
                    MessageBox.Show("Giriş Başarılı! Ana sayfaya yönlendiriliyorsunuz.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    var ana = new AnaForm(rolAdi ?? string.Empty);
                    this.Hide();
                    ana.ShowDialog();
                    this.Close();
                }
                else
                {
                    MessageBox.Show("Hatalı Kullanıcı Adı veya Şifre!", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Giriş yapılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
