namespace RentACarOtomasyonu;

partial class AnaForm
{
    private System.ComponentModel.IContainer components = null;

    private System.Windows.Forms.TabControl tabControlAna;
    private System.Windows.Forms.TabPage tpMusteriler;
    private System.Windows.Forms.TabPage tpArabalar;
    private System.Windows.Forms.TabPage tabDashboard;

    private System.Windows.Forms.Panel pnlToplamArac;
    private System.Windows.Forms.Panel pnlKiradakiArac;
    private System.Windows.Forms.Panel pnlToplamMusteri;
    private System.Windows.Forms.Panel pnlToplamKasa;
    private System.Windows.Forms.Label lblToplamArac;
    private System.Windows.Forms.Label lblKiradakiArac;
    private System.Windows.Forms.Label lblToplamMusteri;
    private System.Windows.Forms.Label lblToplamKasa;
    private System.Windows.Forms.Label lblToplamAracBaslik;
    private System.Windows.Forms.Label lblKiradakiAracBaslik;
    private System.Windows.Forms.Label lblToplamMusteriBaslik;
    private System.Windows.Forms.Label lblToplamKasaBaslik;

    private System.Windows.Forms.Label lblTcNo;
    private System.Windows.Forms.Label lblAdSoyad;
    private System.Windows.Forms.Label lblTelefon;
    private System.Windows.Forms.Label lblEmail;
    private System.Windows.Forms.TextBox txtTcNo;
    private System.Windows.Forms.TextBox txtAdSoyad;
    private System.Windows.Forms.TextBox txtTelefon;
    private System.Windows.Forms.TextBox txtEmail;
    private System.Windows.Forms.Button btnEkle;
    private System.Windows.Forms.Button btnGuncelle;
    private System.Windows.Forms.Button btnSil;
    private System.Windows.Forms.Button btnTemizle;
    private System.Windows.Forms.DataGridView dgvMusteriler;

    private System.Windows.Forms.Label lblPlaka;
    private System.Windows.Forms.Label lblMarka;
    private System.Windows.Forms.Label lblModel;
    private System.Windows.Forms.Label lblYil;
    private System.Windows.Forms.Label lblGunlukUcret;
    private System.Windows.Forms.Label lblDurum;
    private System.Windows.Forms.TextBox txtPlaka;
    private System.Windows.Forms.TextBox txtMarka;
    private System.Windows.Forms.TextBox txtModel;
    private System.Windows.Forms.TextBox txtYil;
    private System.Windows.Forms.TextBox txtGunlukUcret;
    private System.Windows.Forms.ComboBox cmbDurum;
    private System.Windows.Forms.Button btnAracEkle;
    private System.Windows.Forms.Button btnAracGuncelle;
    private System.Windows.Forms.Button btnAracSil;
    private System.Windows.Forms.Button btnAracTemizle;
    private System.Windows.Forms.DataGridView dgvArabalar;

    private System.Windows.Forms.GroupBox gbFiltrele;
    private System.Windows.Forms.Label lblFiltreMarka;
    private System.Windows.Forms.TextBox txtFiltreMarka;
    private System.Windows.Forms.Label lblFiltreDurum;
    private System.Windows.Forms.ComboBox cmbFiltreDurum;
    private System.Windows.Forms.Label lblFiltreMaxFiyat;
    private System.Windows.Forms.TextBox txtFiltreMaxFiyat;
    private System.Windows.Forms.Button btnFiltreUygula;
    private System.Windows.Forms.Button btnFiltreTemizle;

    protected override void Dispose(bool disposing)
    {
        if (disposing && (components != null))
        {
            components.Dispose();
        }
        base.Dispose(disposing);
    }

    private void InitializeComponent()
    {
        this.components = new System.ComponentModel.Container();
        this.SuspendLayout();

        this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
        this.ClientSize = new System.Drawing.Size(1100, 700);
        this.Text = "Rent A Car - Müşteri ve Araç Yönetim Paneli";
        this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
        this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.Sizable;
        this.MaximizeBox = true;
        this.MinimizeBox = true;
        this.Name = "AnaForm";
        this.BackColor = System.Drawing.SystemColors.Control;

        this.ResumeLayout(false);
        this.PerformLayout();
    }
}