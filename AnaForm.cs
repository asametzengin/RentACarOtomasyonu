using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Drawing.Printing;
using System.Linq;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;

namespace RentACarOtomasyonu;

public partial class AnaForm : Form
{
    private const string ConnectionString = "Server=(localdb)\\MSSQLLocalDB;Database=RentACarDB;Trusted_Connection=True;TrustServerCertificate=True;";
    private int? secilenMusteriId;
    private int? secilenAracId;
    private readonly string aktifRol;
    private TabPage tpKiralamalar;
    private ComboBox cmbKiralamaMusteri;
    private ComboBox cmbKiralamaArac;
    private DateTimePicker dtpAlisTarihi;
    private DateTimePicker dtpTeslimTarihi;
    private Label lblToplamTutarGoster;
    private Button btnKirala;
    private Button btnTeslimAl;
    private Button btnYazdir;
    private DataGridView dgvKiralamalar;
    private TabPage tpOdemeler;
    private DataGridView dgvOdemeler;
    private DateTimePicker dtpOdemBaslangic;
    private DateTimePicker dtpOdemBitis;
    private TextBox txtOdemArama;
    private ComboBox cmbOdemeTuru;
    private Button btnOdemeyiOnayla;
    private Label lblToplamTahsilat;
    private ComboBox cmbDashboardYil;
    private Chart chartAylikKiralamalar;
    private Chart chartAracDurumDagilimi;
    private DataGridView dgvSonKiralamalar;
    private int? secilenKiralamaId;
    private int? secilenKiralamaAracId;
    private PrintDocument? printDocument;
    private PrintPreviewDialog? printPreviewDialog;
    private Panel? pnlSidebar;
    private readonly List<Button> sidebarButtons = new();

    public AnaForm(string rol)
    {
        aktifRol = rol ?? string.Empty;
        InitializeComponent();
        
        // HATA ÇÖZÜMÜ 2: Form boyutunu tablolara yetecek kadar büyüttük
        this.Size = new Size(1200, 750);
        this.MinimumSize = new Size(1050, 650);
        this.StartPosition = FormStartPosition.CenterScreen;
        
        OlusturArayuz();
        this.Load += AnaForm_Load;

        btnEkle.Click += btnEkle_Click;
        btnGuncelle.Click += btnGuncelle_Click;
        btnSil.Click += btnSil_Click;
        btnTemizle.Click += btnTemizle_Click;
        dgvMusteriler.CellClick += dgvMusteriler_CellClick;
        dgvMusteriler.SelectionChanged += dgvMusteriler_SelectionChanged;

        btnAracEkle.Click += btnAracEkle_Click;
        btnAracGuncelle.Click += btnAracGuncelle_Click;
        btnAracSil.Click += btnAracSil_Click;
        btnAracTemizle.Click += btnAracTemizle_Click;
        dgvArabalar.CellClick += dgvArabalar_CellClick;
        dgvArabalar.SelectionChanged += dgvArabalar_SelectionChanged;

        btnFiltreUygula.Click += btnFiltreUygula_Click;
        btnFiltreTemizle.Click += btnFiltreTemizle_Click;
    }

    private void AnaForm_Load(object? sender, EventArgs e)
    {
        try
        {
            ApplyModernTheme();
            InitializePrintingComponents();
            EnsureDatabaseSchema();
            this.Text = "Rent A Car - Yönetim Paneli [Rol: " + aktifRol + "]";

            if (!string.IsNullOrWhiteSpace(aktifRol) && aktifRol.Equals("Personel", StringComparison.OrdinalIgnoreCase))
            {
                btnSil.Visible = false;
                btnAracSil.Visible = false;
            }
            else
            {
                btnSil.Visible = true;
                btnAracSil.Visible = true;
            }

            GuncelleDashboard();

            ListeleMusteriler();
            ListeleArabalar();
            YukleKiralamaEkranıData();
            YukleOdemelerData();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Form yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void OlusturArayuz()
    {
        pnlSidebar = new Panel
        {
            Dock = DockStyle.Left,
            Width = 220,
            Padding = new Padding(18),
            BackColor = Color.FromArgb(15, 23, 42)
        };

        var lblLogo = new Label
        {
            Text = "RENT A CAR",
            Dock = DockStyle.Top,
            Height = 56,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font("Segoe UI Semibold", 14F, FontStyle.Bold),
            ForeColor = Color.FromArgb(240, 242, 245)
        };
        pnlSidebar.Controls.Add(lblLogo);

        var pnlNav = new Panel
        {
            Dock = DockStyle.Top,
            Height = 220,
            Padding = new Padding(0, 12, 0, 0),
            BackColor = Color.Transparent
        };

        var btnDashboard = CreateSidebarButton("Dashboard", 0);
        var btnMusteriler = CreateSidebarButton("Müşteriler", 1);
        var btnArabalar = CreateSidebarButton("Araçlar", 2);
        var btnKiralamalar = CreateSidebarButton("Kiralama İşlemleri", 3);
        var btnOdemeler = CreateSidebarButton("Ödemeler", 4);

        pnlNav.Controls.Add(btnDashboard);
        pnlNav.Controls.Add(btnMusteriler);
        pnlNav.Controls.Add(btnArabalar);
        pnlNav.Controls.Add(btnKiralamalar);
        pnlNav.Controls.Add(btnOdemeler);
        pnlSidebar.Controls.Add(pnlNav);

        tabControlAna = new TabControl
        {
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 10F),
            ItemSize = new Size(0, 1),
            SizeMode = TabSizeMode.Fixed
        };

        tabDashboard = new TabPage("Genel Bakış") { Padding = new Padding(10) };
        tpMusteriler = new TabPage("Müşteri Yönetimi") { Padding = new Padding(10) };
        tpArabalar = new TabPage("Araç Yönetimi") { Padding = new Padding(10) };
        tpKiralamalar = new TabPage("Kiralama İşlemleri") { Padding = new Padding(10) };

        tabControlAna.TabPages.Add(tabDashboard);
        tabControlAna.TabPages.Add(tpMusteriler);
        tabControlAna.TabPages.Add(tpArabalar);
        tabControlAna.TabPages.Add(tpKiralamalar);
        tpOdemeler = new TabPage("Ödemeler") { Padding = new Padding(10) };
        tabControlAna.TabPages.Add(tpOdemeler);
        tabControlAna.SelectedIndex = 0;

        this.Controls.Add(pnlSidebar);
        this.Controls.Add(tabControlAna);
        pnlSidebar.SendToBack();
        tabControlAna.BringToFront();
        tabControlAna.SelectedIndexChanged += TabControlAna_SelectedIndexChanged;

        OlusturDashboardSayfasi();
        OlusturMusteriSayfasi();
        OlusturAracSayfasi();
        OlusturKiralamaSayfasi();
        OlusturOdemelerSayfasi();
        UpdateSidebarSelection(0);
    }

    private void TabControlAna_SelectedIndexChanged(object? sender, EventArgs e)
    {
        UpdateSidebarSelection(tabControlAna.SelectedIndex);

        if (tabControlAna.SelectedIndex == 0)
        {
            GuncelleDashboard();
        }
        else if (tabControlAna.SelectedIndex == 3)
        {
            YukleKiralamaEkranıData();
        }
        else if (tabControlAna.SelectedIndex == 4)
        {
            YukleOdemelerData();
        }
    }

    private Button CreateSidebarButton(string text, int index)
    {
        var button = new Button
        {
            Text = text,
            Dock = DockStyle.Top,
            Height = 42,
            FlatStyle = FlatStyle.Flat,
            Margin = new Padding(0, 0, 0, 8),
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(16, 0, 0, 0),
            Font = new Font("Segoe UI", 10F, FontStyle.Bold),
            ForeColor = Color.FromArgb(226, 232, 240),
            BackColor = Color.Transparent,
            Cursor = Cursors.Hand
        };

        button.FlatAppearance.BorderSize = 0;
        button.Click += SidebarButton_Click;
        sidebarButtons.Add(button);
        return button;
    }

    private void SidebarButton_Click(object? sender, EventArgs e)
    {
        if (sender is not Button button) return;
        var index = sidebarButtons.IndexOf(button);
        if (index >= 0 && tabControlAna != null)
        {
            tabControlAna.SelectedIndex = index;
        }
    }

    private void UpdateSidebarSelection(int selectedIndex)
    {
        for (int i = 0; i < sidebarButtons.Count; i++)
        {
            var button = sidebarButtons[i];
            bool active = i == selectedIndex;
            button.BackColor = active ? Color.FromArgb(16, 185, 129) : Color.Transparent;
            button.ForeColor = active ? Color.White : Color.FromArgb(226, 232, 240);
            button.FlatAppearance.MouseOverBackColor = active ? Color.FromArgb(5, 150, 105) : Color.FromArgb(30, 41, 59);
        }
    }

    private void ConfigureDashboardCard(Panel panel, Color baseColor)
    {
        // Kartların gerçek rengi burada saklanıyor. Böylece tema güncellendiğinde
        // veya mouse kartın üzerine geldiğinde renk kaybolmuyor.
        panel.Tag = baseColor;
        panel.BackColor = baseColor;
        panel.MouseEnter += DashboardCard_MouseEnter;
        panel.MouseLeave += DashboardCard_MouseLeave;
    }

    private void DashboardCard_MouseEnter(object? sender, EventArgs e)
    {
        if (sender is not Panel panel || panel.Tag is not Color baseColor) return;
        panel.BackColor = LightenColor(baseColor, 0.08f);
    }

    private void DashboardCard_MouseLeave(object? sender, EventArgs e)
    {
        if (sender is not Panel panel || panel.Tag is not Color baseColor) return;
        panel.BackColor = baseColor;
    }

    private static Color LightenColor(Color color, float factor)
    {
        return Color.FromArgb(
            Math.Min(255, (int)(color.R + (255 - color.R) * factor)),
            Math.Min(255, (int)(color.G + (255 - color.G) * factor)),
            Math.Min(255, (int)(color.B + (255 - color.B) * factor)));
    }

    private static Color DarkenColor(Color color, float factor)
    {
        return Color.FromArgb(
            Math.Max(0, (int)(color.R * (1f - factor))),
            Math.Max(0, (int)(color.G * (1f - factor))),
            Math.Max(0, (int)(color.B * (1f - factor))));
    }

    private Panel CreateDashboardIcon(Color cardColor, string iconType)
    {
        var iconPanel = new Panel
        {
            Size = new Size(48, 48),
            BackColor = Color.Transparent,
            Margin = new Padding(0),
            Cursor = Cursors.Default,
            Tag = cardColor
        };

        iconPanel.Paint += (s, e) =>
        {
            if (iconPanel.Tag is Color baseColor)
            {
                using var brush = new SolidBrush(DarkenColor(baseColor, 0.20f));
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                e.Graphics.FillEllipse(brush, 1, 1, iconPanel.Width - 3, iconPanel.Height - 3);
            }

            DrawDashboardIcon(e.Graphics, iconPanel.ClientRectangle, iconType);
        };
        return iconPanel;
    }

    private static void DrawDashboardIcon(Graphics graphics, Rectangle bounds, string iconType)
    {
        graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

        using var pen = new Pen(Color.White, 2.4f);
        pen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
        pen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
        pen.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;

        float cx = bounds.Width / 2f;
        float cy = bounds.Height / 2f;

        switch (iconType)
        {
            case "car":
                graphics.DrawLine(pen, 9, 29, 39, 29);
                graphics.DrawLine(pen, 12, 29, 14, 20);
                graphics.DrawLine(pen, 14, 20, 34, 20);
                graphics.DrawLine(pen, 34, 20, 37, 29);
                graphics.DrawLine(pen, 17, 20, 20, 14);
                graphics.DrawLine(pen, 20, 14, 29, 14);
                graphics.DrawLine(pen, 29, 14, 33, 20);
                graphics.DrawEllipse(pen, 13, 26, 7, 7);
                graphics.DrawEllipse(pen, 30, 26, 7, 7);
                break;

            case "key":
                graphics.DrawEllipse(pen, 8, 13, 14, 14);
                graphics.DrawLine(pen, 21, 20, 38, 20);
                graphics.DrawLine(pen, 31, 20, 31, 26);
                graphics.DrawLine(pen, 36, 20, 36, 24);
                break;

            case "users":
                graphics.DrawEllipse(pen, 9, 9, 12, 12);
                graphics.DrawArc(pen, 6, 23, 18, 14, 180, 180);
                graphics.DrawEllipse(pen, 27, 12, 10, 10);
                graphics.DrawArc(pen, 25, 24, 16, 12, 180, 180);
                break;

            case "wallet":
                graphics.DrawRectangle(pen, 7, 12, 34, 24);
                graphics.DrawLine(pen, 7, 18, 41, 18);
                graphics.DrawLine(pen, 29, 25, 41, 25);
                graphics.DrawEllipse(pen, 34, 23, 4, 4);
                break;
        }
    }

    // KİRALAMA ÖNYÜZ
    private void OlusturKiralamaSayfasi()
    {
        var pnlSolKiralama = new Panel { Dock = DockStyle.Left, Width = 320, Padding = new Padding(10, 10, 10, 10), Margin = new Padding(0, 0, 10, 0) };
        var pnlSagKiralama = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 10, 10, 10) };

        var lblMusteri = new Label { Text = "Müşteri Seçin:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 10) };
        cmbKiralamaMusteri = new ComboBox { Location = new Point(10, 35), Size = new Size(260, 27), DropDownStyle = ComboBoxStyle.DropDownList };

        var lblArac = new Label { Text = "Araç Seçin (Müsait):", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 75) };
        cmbKiralamaArac = new ComboBox { Location = new Point(10, 100), Size = new Size(260, 27), DropDownStyle = ComboBoxStyle.DropDownList };

        var lblAlis = new Label { Text = "Alış Tarihi:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 140) };
        dtpAlisTarihi = new DateTimePicker { Location = new Point(10, 165), Size = new Size(260, 27), Format = DateTimePickerFormat.Short, MinDate = DateTime.Today };

        var lblTeslim = new Label { Text = "Teslim Tarihi:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 205) };
        dtpTeslimTarihi = new DateTimePicker { Location = new Point(10, 230), Size = new Size(260, 27), Format = DateTimePickerFormat.Short, MinDate = DateTime.Today };

        var lblTutarBaslik = new Label { Text = "Toplam Hesaplanan Tutar:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 270) };
        lblToplamTutarGoster = new Label { Text = "0,00 TL", AutoSize = true, Font = new Font("Segoe UI", 14F, FontStyle.Bold), ForeColor = Color.FromArgb(46, 204, 113), Location = new Point(10, 295) };

        btnKirala = new Button { Text = "Aracı Kirala", Location = new Point(10, 340), Size = new Size(120, 40) };
        btnTeslimAl = new Button { Text = "Aracı Teslim Al", Location = new Point(145, 340), Size = new Size(120, 40) };
        btnYazdir = new Button { Text = "🖨️ Sözleşme / Makbuz Yazdır", Location = new Point(10, 390), Size = new Size(255, 40) };

        dgvKiralamalar = new DataGridView
        {
            Name = "dgvKiralamalar",
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AllowUserToResizeColumns = false,
            ScrollBars = ScrollBars.Vertical,
            AutoGenerateColumns = false,
            ReadOnly = true,
            MultiSelect = false,
            RowHeadersVisible = false
        };

        dtpAlisTarihi.ValueChanged += (s, e) =>
        {
            if (dtpTeslimTarihi.Value.Date < dtpAlisTarihi.Value.Date)
            {
                dtpTeslimTarihi.Value = dtpAlisTarihi.Value.Date;
            }
            dtpTeslimTarihi.MinDate = dtpAlisTarihi.Value.Date;
            HesaplaKiralamaTutari();
        };
        dtpTeslimTarihi.ValueChanged += (s, e) => HesaplaKiralamaTutari();
        cmbKiralamaArac.SelectedIndexChanged += (s, e) => HesaplaKiralamaTutari();
        btnKirala.Click += btnKirala_Click;
        btnTeslimAl.Click += btnTeslimAl_Click;
        btnYazdir.Click += btnYazdir_Click;
        dgvKiralamalar.CellClick += dgvKiralamalar_CellClick;
        dgvKiralamalar.SelectionChanged += dgvKiralamalar_SelectionChanged;

        pnlSolKiralama.Controls.Add(lblMusteri);
        pnlSolKiralama.Controls.Add(cmbKiralamaMusteri);
        pnlSolKiralama.Controls.Add(lblArac);
        pnlSolKiralama.Controls.Add(cmbKiralamaArac);
        pnlSolKiralama.Controls.Add(lblAlis);
        pnlSolKiralama.Controls.Add(dtpAlisTarihi);
        pnlSolKiralama.Controls.Add(lblTeslim);
        pnlSolKiralama.Controls.Add(dtpTeslimTarihi);
        pnlSolKiralama.Controls.Add(lblTutarBaslik);
        pnlSolKiralama.Controls.Add(lblToplamTutarGoster);
        pnlSolKiralama.Controls.Add(btnKirala);
        pnlSolKiralama.Controls.Add(btnTeslimAl);
        pnlSolKiralama.Controls.Add(btnYazdir);

        pnlSagKiralama.Controls.Add(dgvKiralamalar);

        tpKiralamalar.Controls.Add(pnlSagKiralama);
        tpKiralamalar.Controls.Add(pnlSolKiralama);
    }

    private void OlusturOdemelerSayfasi()
    {
        var pnlFiltre = new Panel { Dock = DockStyle.Top, Height = 145, Padding = new Padding(10), BackColor = Color.FromArgb(30, 41, 59) };
        var pnlIcerik = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 15, 10, 10) };

        var lblBaslik = new Label { Text = "Ödemeler", Font = new Font("Segoe UI", 14F, FontStyle.Bold), ForeColor = Color.White, AutoSize = true, Location = new Point(10, 10) };
        var lblBaslangic = new Label { Text = "Başlangıç Tarihi:", AutoSize = true, ForeColor = Color.White, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Location = new Point(10, 50) };
        dtpOdemBaslangic = new DateTimePicker { Format = DateTimePickerFormat.Short, Location = new Point(10, 70), Size = new Size(140, 29), Value = DateTime.Today.AddDays(-30) };
        var lblBitis = new Label { Text = "Bitiş Tarihi:", AutoSize = true, ForeColor = Color.White, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Location = new Point(170, 50) };
        dtpOdemBitis = new DateTimePicker { Format = DateTimePickerFormat.Short, Location = new Point(170, 70), Size = new Size(140, 29), Value = DateTime.Today };
        var lblArama = new Label { Text = "Müşteri / Plaka Ara:", AutoSize = true, ForeColor = Color.White, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Location = new Point(340, 50) };
        txtOdemArama = new TextBox { Location = new Point(340, 70), Size = new Size(240, 29) };
        var lblOdemeTuru = new Label { Text = "Ödeme Türü Seçin:", AutoSize = true, ForeColor = Color.White, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Location = new Point(600, 50) };
        cmbOdemeTuru = new ComboBox { Location = new Point(600, 70), Size = new Size(170, 29), DropDownStyle = ComboBoxStyle.DropDownList };
        cmbOdemeTuru.Items.AddRange(new object[] { "Nakit", "Kredi Kartı", "Havale/EFT" });
        cmbOdemeTuru.SelectedIndex = 0;
        btnOdemeyiOnayla = new Button
        {
            Text = "Ödemeyi Onayla",
            Location = new Point(cmbOdemeTuru.Right + 10, cmbOdemeTuru.Top),
            Size = new Size(160, 35),
            AutoSize = false,
            Padding = new Padding(0),
            Margin = new Padding(0),
            TextAlign = ContentAlignment.MiddleCenter,
            Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat,
            UseCompatibleTextRendering = true
        };
        lblToplamTahsilat = new Label { Text = "Toplam Tahsilat: 0,00 TL", AutoSize = true, Font = new Font("Segoe UI", 12F, FontStyle.Bold), ForeColor = Color.FromArgb(46, 204, 113), Location = new Point(10, 110) };

        dgvOdemeler = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AllowUserToResizeColumns = false,
            ScrollBars = ScrollBars.Vertical,
            AutoGenerateColumns = false,
            ReadOnly = true,
            MultiSelect = false,
            RowHeadersVisible = false,
            Name = "dgvOdemeler"
        };

        dtpOdemBaslangic.ValueChanged += (s, e) => YukleOdemelerData();
        dtpOdemBitis.ValueChanged += (s, e) => YukleOdemelerData();
        txtOdemArama.TextChanged += (s, e) => YukleOdemelerData();
        btnOdemeyiOnayla.Click += btnOdemeyiOnayla_Click;

        pnlFiltre.Controls.Add(lblBaslik);
        pnlFiltre.Controls.Add(lblBaslangic);
        pnlFiltre.Controls.Add(dtpOdemBaslangic);
        pnlFiltre.Controls.Add(lblBitis);
        pnlFiltre.Controls.Add(dtpOdemBitis);
        pnlFiltre.Controls.Add(lblArama);
        pnlFiltre.Controls.Add(txtOdemArama);
        pnlFiltre.Controls.Add(lblOdemeTuru);
        pnlFiltre.Controls.Add(cmbOdemeTuru);
        pnlFiltre.Controls.Add(btnOdemeyiOnayla);
        pnlFiltre.Controls.Add(lblToplamTahsilat);

        pnlIcerik.Controls.Add(dgvOdemeler);

        tpOdemeler.Controls.Add(pnlIcerik);
        tpOdemeler.Controls.Add(pnlFiltre);
    }

    // DASHBOARD
    private void OlusturDashboardSayfasi()
    {
        Color darkBg = Color.FromArgb(15, 23, 42);
        Color blue = Color.FromArgb(37, 99, 235);
        Color orange = Color.FromArgb(217, 119, 6);
        Color green = Color.FromArgb(16, 185, 129);
        Color purple = Color.FromArgb(147, 51, 234);
        Color cardBg = Color.FromArgb(30, 41, 59);

        tabDashboard.BackColor = darkBg;
        tabDashboard.Padding = new Padding(14);

        var pnlKartlar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 142,
            Padding = new Padding(0, 0, 0, 10),
            BackColor = Color.Transparent
        };

        var kartTablo = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };

        for (int i = 0; i < 4; i++)
            kartTablo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));

        kartTablo.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        pnlToplamArac = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 8, 0),
            BackColor = blue,
            BorderStyle = BorderStyle.None,
            Padding = new Padding(16),
            Name = "pnlToplamArac"
        };
        ConfigureDashboardCard(pnlToplamArac, blue);

        var pnlToplamAracIcon = CreateDashboardIcon(blue, "car");
        pnlToplamAracIcon.Location = new Point(16, 16);

        lblToplamAracBaslik = new Label
        {
            Text = "Toplam Araç",
            Location = new Point(78, 14),
            Size = new Size(220, 22),
            ForeColor = Color.FromArgb(219, 234, 254),
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
            AutoSize = false
        };

        lblToplamArac = new Label
        {
            Text = "0",
            Location = new Point(78, 34),
            Size = new Size(220, 42),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 25F, FontStyle.Bold),
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleLeft
        };

        var lblToplamAracSubtitle = new Label
        {
            Text = "Tüm araçlar",
            Location = new Point(78, 78),
            Size = new Size(220, 20),
            ForeColor = Color.FromArgb(219, 234, 254),
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
            AutoSize = false
        };

        pnlToplamArac.Controls.Add(pnlToplamAracIcon);
        pnlToplamArac.Controls.Add(lblToplamAracBaslik);
        pnlToplamArac.Controls.Add(lblToplamArac);
        pnlToplamArac.Controls.Add(lblToplamAracSubtitle);

        pnlKiradakiArac = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 8, 0),
            BackColor = orange,
            BorderStyle = BorderStyle.None,
            Padding = new Padding(16),
            Name = "pnlKiradakiArac"
        };
        ConfigureDashboardCard(pnlKiradakiArac, orange);

        var pnlKiradakiAracIcon = CreateDashboardIcon(orange, "key");
        pnlKiradakiAracIcon.Location = new Point(16, 16);

        lblKiradakiAracBaslik = new Label
        {
            Text = "Aktif Kiralama",
            Location = new Point(78, 14),
            Size = new Size(220, 22),
            ForeColor = Color.FromArgb(255, 237, 213),
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
            AutoSize = false
        };

        lblKiradakiArac = new Label
        {
            Text = "0",
            Location = new Point(78, 34),
            Size = new Size(220, 42),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 25F, FontStyle.Bold),
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleLeft
        };

        var lblKiradakiAracSubtitle = new Label
        {
            Text = "Devam eden kiralamalar",
            Location = new Point(78, 78),
            Size = new Size(220, 20),
            ForeColor = Color.FromArgb(255, 237, 213),
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
            AutoSize = false
        };

        pnlKiradakiArac.Controls.Add(pnlKiradakiAracIcon);
        pnlKiradakiArac.Controls.Add(lblKiradakiAracBaslik);
        pnlKiradakiArac.Controls.Add(lblKiradakiArac);
        pnlKiradakiArac.Controls.Add(lblKiradakiAracSubtitle);

        pnlToplamMusteri = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 8, 0),
            BackColor = green,
            BorderStyle = BorderStyle.None,
            Padding = new Padding(16),
            Name = "pnlToplamMusteri"
        };
        ConfigureDashboardCard(pnlToplamMusteri, green);

        var pnlToplamMusteriIcon = CreateDashboardIcon(green, "users");
        pnlToplamMusteriIcon.Location = new Point(16, 16);

        lblToplamMusteriBaslik = new Label
        {
            Text = "Toplam Müşteri",
            Location = new Point(78, 14),
            Size = new Size(220, 22),
            ForeColor = Color.FromArgb(209, 250, 229),
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
            AutoSize = false
        };

        lblToplamMusteri = new Label
        {
            Text = "0",
            Location = new Point(78, 34),
            Size = new Size(220, 42),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 25F, FontStyle.Bold),
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleLeft
        };

        var lblToplamMusteriSubtitle = new Label
        {
            Text = "Kayıtlı müşteriler",
            Location = new Point(78, 78),
            Size = new Size(220, 20),
            ForeColor = Color.FromArgb(209, 250, 229),
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
            AutoSize = false
        };

        pnlToplamMusteri.Controls.Add(pnlToplamMusteriIcon);
        pnlToplamMusteri.Controls.Add(lblToplamMusteriBaslik);
        pnlToplamMusteri.Controls.Add(lblToplamMusteri);
        pnlToplamMusteri.Controls.Add(lblToplamMusteriSubtitle);

        pnlToplamKasa = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            BackColor = purple,
            BorderStyle = BorderStyle.None,
            Padding = new Padding(16),
            Name = "pnlToplamKasa"
        };
        ConfigureDashboardCard(pnlToplamKasa, purple);

        var pnlToplamKasaIcon = CreateDashboardIcon(purple, "wallet");
        pnlToplamKasaIcon.Location = new Point(16, 16);

        lblToplamKasaBaslik = new Label
        {
            Text = "Toplam Kasa",
            Location = new Point(78, 14),
            Size = new Size(230, 22),
            ForeColor = Color.FromArgb(243, 232, 255),
            Font = new Font("Segoe UI", 9.5F, FontStyle.Regular),
            AutoSize = false
        };

        lblToplamKasa = new Label
        {
            Text = "0,00 TL",
            Location = new Point(78, 34),
            Size = new Size(260, 42),
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 20F, FontStyle.Bold),
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleLeft
        };

        var lblToplamKasaSubtitle = new Label
        {
            Text = "Toplam tahsilat",
            Location = new Point(78, 78),
            Size = new Size(230, 20),
            ForeColor = Color.FromArgb(243, 232, 255),
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular),
            AutoSize = false
        };

        pnlToplamKasa.Controls.Add(pnlToplamKasaIcon);
        pnlToplamKasa.Controls.Add(lblToplamKasaBaslik);
        pnlToplamKasa.Controls.Add(lblToplamKasa);
        pnlToplamKasa.Controls.Add(lblToplamKasaSubtitle);

        kartTablo.Controls.Add(pnlToplamArac, 0, 0);
        kartTablo.Controls.Add(pnlKiradakiArac, 1, 0);
        kartTablo.Controls.Add(pnlToplamMusteri, 2, 0);
        kartTablo.Controls.Add(pnlToplamKasa, 3, 0);
        pnlKartlar.Controls.Add(kartTablo);

        var pnlGrafikler = new Panel
        {
            Dock = DockStyle.Top,
            Height = 350,
            Padding = new Padding(0, 0, 0, 10),
            BackColor = Color.Transparent
        };

        var grafikTablo = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = Color.Transparent,
            Margin = new Padding(0),
            Padding = new Padding(0)
        };
        grafikTablo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65F));
        grafikTablo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35F));
        grafikTablo.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

        var pnlAylikTrend = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, 8, 0),
            Padding = new Padding(14),
            BackColor = cardBg
        };

        var pnlAylikHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 36,
            BackColor = Color.Transparent
        };

        var lblAylikTrendBaslik = new Label
        {
            Text = "Aylık Kiralama Trendleri",
            Dock = DockStyle.Left,
            Width = 260,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 11F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        cmbDashboardYil = new ComboBox
        {
            Dock = DockStyle.Right,
            Width = 115,
            DropDownStyle = ComboBoxStyle.DropDownList
        };

        int currentYear = DateTime.Today.Year;
        for (int year = currentYear; year >= currentYear - 4; year--)
            cmbDashboardYil.Items.Add(year.ToString());

        cmbDashboardYil.SelectedIndex = 0;
        cmbDashboardYil.SelectedIndexChanged += (s, e) => GuncelleDashboard();

        pnlAylikHeader.Controls.Add(cmbDashboardYil);
        pnlAylikHeader.Controls.Add(lblAylikTrendBaslik);

        chartAylikKiralamalar = new Chart
        {
            Dock = DockStyle.Fill,
            BackColor = Color.Transparent,
            Palette = ChartColorPalette.SeaGreen
        };

        var aylikArea = new ChartArea("AylikArea")
        {
            BackColor = darkBg,
            AxisX =
            {
                MajorGrid = { LineColor = Color.FromArgb(40, 51, 70) },
                LineColor = Color.FromArgb(71, 85, 105),
                LabelStyle = { ForeColor = Color.FromArgb(203, 213, 225), Font = new Font("Segoe UI", 8F) },
                MajorTickMark = { LineColor = Color.FromArgb(71, 85, 105) }
            },
            AxisY =
            {
                MajorGrid = { LineColor = Color.FromArgb(40, 51, 70) },
                LineColor = Color.FromArgb(71, 85, 105),
                LabelStyle = { ForeColor = Color.FromArgb(203, 213, 225), Font = new Font("Segoe UI", 8F) },
                MajorTickMark = { LineColor = Color.FromArgb(71, 85, 105) }
            }
        };

        chartAylikKiralamalar.ChartAreas.Add(aylikArea);
        chartAylikKiralamalar.Legends.Add(new Legend { Enabled = false });
        chartAylikKiralamalar.Series.Add(new Series("Kiralama")
        {
            ChartType = SeriesChartType.Spline,
            BorderWidth = 3,
            Color = green,
            MarkerStyle = MarkerStyle.Circle,
            MarkerSize = 7,
            MarkerColor = Color.White,
            IsValueShownAsLabel = false
        });
        chartAylikKiralamalar.Titles.Add(new Title(
            "Aylık Kiralama",
            Docking.Top,
            new Font("Segoe UI", 9F, FontStyle.Bold),
            Color.White));

        pnlAylikTrend.Controls.Add(chartAylikKiralamalar);
        pnlAylikTrend.Controls.Add(pnlAylikHeader);

        var pnlDurumDagilimi = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            Padding = new Padding(14),
            BackColor = cardBg
        };

        var lblDurumDagilimiBaslik = new Label
        {
            Text = "Araç Durum Dağılımı",
            Dock = DockStyle.Top,
            Height = 36,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 11F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        chartAracDurumDagilimi = new Chart
        {
            Dock = DockStyle.Fill,
            BackColor = Color.Transparent,
            Palette = ChartColorPalette.None
        };

        var durumArea = new ChartArea("DurumArea")
        {
            BackColor = darkBg,
            AxisX = { Enabled = AxisEnabled.False },
            AxisY = { Enabled = AxisEnabled.False }
        };

        chartAracDurumDagilimi.ChartAreas.Add(durumArea);
        chartAracDurumDagilimi.Legends.Add(new Legend
        {
            Docking = Docking.Right,
            Alignment = StringAlignment.Center,
            BackColor = Color.Transparent,
            ForeColor = Color.White,
            LegendStyle = LegendStyle.Column,
            Font = new Font("Segoe UI", 8.5F, FontStyle.Regular)
        });

        var durumSeries = new Series("Durum")
        {
            ChartType = SeriesChartType.Doughnut,
            IsValueShownAsLabel = true,
            LabelForeColor = Color.White
        };
        durumSeries["DoughnutRadius"] = "55";
        chartAracDurumDagilimi.Series.Add(durumSeries);

        pnlDurumDagilimi.Controls.Add(chartAracDurumDagilimi);
        pnlDurumDagilimi.Controls.Add(lblDurumDagilimiBaslik);

        grafikTablo.Controls.Add(pnlAylikTrend, 0, 0);
        grafikTablo.Controls.Add(pnlDurumDagilimi, 1, 0);
        pnlGrafikler.Controls.Add(grafikTablo);

        var pnlAlt = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0),
            BackColor = Color.Transparent
        };

        var pnlAltHeader = new Panel
        {
            Dock = DockStyle.Top,
            Height = 38,
            BackColor = Color.Transparent
        };

        var lblSonKiralamalarBaslik = new Label
        {
            Text = "Son Kiralamalar",
            Dock = DockStyle.Left,
            Width = 220,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 12F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleLeft
        };

        pnlAltHeader.Controls.Add(lblSonKiralamalarBaslik);

        dgvSonKiralamalar = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AllowUserToResizeColumns = false,
            ScrollBars = ScrollBars.Vertical,
            AutoGenerateColumns = false,
            ReadOnly = true,
            MultiSelect = false,
            RowHeadersVisible = false,
            EnableHeadersVisualStyles = false,
            BackgroundColor = cardBg,
            BorderStyle = BorderStyle.None,
            Name = "dgvSonKiralamalar"
        };

        dgvSonKiralamalar.ColumnHeadersDefaultCellStyle.BackColor = darkBg;
        dgvSonKiralamalar.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        dgvSonKiralamalar.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        dgvSonKiralamalar.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        dgvSonKiralamalar.DefaultCellStyle.BackColor = cardBg;
        dgvSonKiralamalar.DefaultCellStyle.ForeColor = Color.White;
        dgvSonKiralamalar.DefaultCellStyle.SelectionBackColor = blue;
        dgvSonKiralamalar.DefaultCellStyle.SelectionForeColor = Color.White;
        dgvSonKiralamalar.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
        dgvSonKiralamalar.AllowUserToResizeRows = false;
        dgvSonKiralamalar.GridColor = Color.FromArgb(51, 65, 85);
        dgvSonKiralamalar.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(35, 48, 69);
        dgvSonKiralamalar.AlternatingRowsDefaultCellStyle.ForeColor = Color.White;

        pnlAlt.Controls.Add(dgvSonKiralamalar);
        pnlAlt.Controls.Add(pnlAltHeader);

        tabDashboard.Controls.Add(pnlAlt);
        tabDashboard.Controls.Add(pnlGrafikler);
        tabDashboard.Controls.Add(pnlKartlar);
    }

    private void OlusturMusteriSayfasi()
    {
        var pnlSolMusteri = new Panel { Dock = DockStyle.Left, Width = 320, Padding = new Padding(10, 10, 10, 10), Margin = new Padding(0, 0, 10, 0) };
        var pnlSagMusteri = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 10, 10, 10) };

        lblTcNo = new Label { Text = "T.C. Kimlik No:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 10) };
        txtTcNo = new TextBox { Location = new Point(10, 35), Size = new Size(260, 27), MaxLength = 11, Name = "txtTcNo" };

        lblAdSoyad = new Label { Text = "Ad Soyad:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 75) };
        txtAdSoyad = new TextBox { Location = new Point(10, 100), Size = new Size(260, 27), Name = "txtAdSoyad" };

        lblTelefon = new Label { Text = "Telefon:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 140) };
        txtTelefon = new TextBox { Location = new Point(10, 165), Size = new Size(260, 27), Name = "txtTelefon" };

        lblEmail = new Label { Text = "E-Posta:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 205) };
        txtEmail = new TextBox { Location = new Point(10, 230), Size = new Size(260, 27), Name = "txtEmail" };

        btnEkle = new Button { Text = "Müşteri Ekle", Location = new Point(10, 285), Size = new Size(120, 38), Name = "btnEkle" };
        btnGuncelle = new Button { Text = "Müşteri Güncelle", Location = new Point(145, 285), Size = new Size(120, 38), Name = "btnGuncelle" };
        btnSil = new Button { Text = "Müşteri Sil", Location = new Point(10, 335), Size = new Size(120, 38), Name = "btnSil" };
        btnTemizle = new Button { Text = "Temizle", Location = new Point(145, 335), Size = new Size(120, 38), Name = "btnTemizle" };

        dgvMusteriler = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AllowUserToResizeColumns = false,
            ScrollBars = ScrollBars.Vertical,
            AutoGenerateColumns = false,
            ReadOnly = true,
            MultiSelect = false,
            Name = "dgvMusteriler"
        };

        pnlSagMusteri.Controls.Add(dgvMusteriler);

        tpMusteriler.Padding = new Padding(10);
        tpMusteriler.Controls.Add(pnlSagMusteri);
        tpMusteriler.Controls.Add(pnlSolMusteri);

        pnlSolMusteri.Controls.Add(lblTcNo);
        pnlSolMusteri.Controls.Add(txtTcNo);
        pnlSolMusteri.Controls.Add(lblAdSoyad);
        pnlSolMusteri.Controls.Add(txtAdSoyad);
        pnlSolMusteri.Controls.Add(lblTelefon);
        pnlSolMusteri.Controls.Add(txtTelefon);
        pnlSolMusteri.Controls.Add(lblEmail);
        pnlSolMusteri.Controls.Add(txtEmail);
        pnlSolMusteri.Controls.Add(btnEkle);
        pnlSolMusteri.Controls.Add(btnGuncelle);
        pnlSolMusteri.Controls.Add(btnSil);
        pnlSolMusteri.Controls.Add(btnTemizle);
    }

    private void OlusturAracSayfasi()
    {
        var pnlSolArac = new Panel { Dock = DockStyle.Left, Width = 320, Padding = new Padding(10, 10, 10, 10), Margin = new Padding(0, 0, 10, 0) };
        var pnlSagArac = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 10, 10, 10) };

        lblPlaka = new Label { Text = "Plaka:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 10) };
        txtPlaka = new TextBox { Location = new Point(10, 35), Size = new Size(260, 27), Name = "txtPlaka" };

        lblMarka = new Label { Text = "Marka:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 75) };
        txtMarka = new TextBox { Location = new Point(10, 100), Size = new Size(260, 27), Name = "txtMarka" };

        lblModel = new Label { Text = "Model:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 140) };
        txtModel = new TextBox { Location = new Point(10, 165), Size = new Size(260, 27), Name = "txtModel" };

        lblYil = new Label { Text = "Yıl:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 205) };
        txtYil = new TextBox { Location = new Point(10, 230), Size = new Size(260, 27), Name = "txtYil" };

        lblGunlukUcret = new Label { Text = "Günlük Ücret:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 270) };
        txtGunlukUcret = new TextBox { Location = new Point(10, 295), Size = new Size(260, 27), Name = "txtGunlukUcret" };

        lblDurum = new Label { Text = "Durum:", AutoSize = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold), Location = new Point(10, 335) };
        cmbDurum = new ComboBox { Location = new Point(10, 360), Size = new Size(260, 27), Name = "cmbDurum" };
        cmbDurum.Items.Add("Musait");
        cmbDurum.Items.Add("Kirada");
        cmbDurum.SelectedIndex = 0;

        btnAracEkle = new Button { Text = "Araç Ekle", Location = new Point(10, 415), Size = new Size(120, 38), Name = "btnAracEkle" };
        btnAracGuncelle = new Button { Text = "Araç Güncelle", Location = new Point(145, 415), Size = new Size(120, 38), Name = "btnAracGuncelle" };
        btnAracSil = new Button { Text = "Araç Sil", Location = new Point(10, 465), Size = new Size(120, 38), Name = "btnAracSil" };
        btnAracTemizle = new Button { Text = "Temizle", Location = new Point(145, 465), Size = new Size(120, 38), Name = "btnAracTemizle" };

        gbFiltrele = new GroupBox
        {
            Text = "Araç Filtrele",
            Dock = DockStyle.Top,
            Height = 85,
            Padding = new Padding(10, 12, 10, 10),
            Margin = new Padding(0),
            Name = "gbFiltrele",
            Font = new Font("Segoe UI", 9F, FontStyle.Bold)
        };

        lblFiltreMarka = new Label { Text = "Marka / Model Ara", AutoSize = true, Font = new Font("Segoe UI", 9F), Location = new Point(10, 20) };
        txtFiltreMarka = new TextBox { Location = new Point(10, 37), Size = new Size(130, 25), Name = "txtFiltreMarka" };

        lblFiltreDurum = new Label { Text = "Durum", AutoSize = true, Font = new Font("Segoe UI", 9F), Location = new Point(150, 20) };
        cmbFiltreDurum = new ComboBox { Location = new Point(150, 37), Size = new Size(100, 25), Name = "cmbFiltreDurum", DropDownStyle = ComboBoxStyle.DropDownList };
        cmbFiltreDurum.Items.Add("Tümü");
        cmbFiltreDurum.Items.Add("Musait");
        cmbFiltreDurum.Items.Add("Kirada");
        cmbFiltreDurum.SelectedIndex = 0;

        lblFiltreMaxFiyat = new Label { Text = "Maks. Fiyat (TL)", AutoSize = true, Font = new Font("Segoe UI", 9F), Location = new Point(260, 20) };
        txtFiltreMaxFiyat = new TextBox { Location = new Point(260, 37), Size = new Size(100, 25), Name = "txtFiltreMaxFiyat" };

        btnFiltreUygula = new Button
        {
            Text = "Ara",
            Location = new Point(370, 33),
            Size = new Size(95, 34),
            MinimumSize = new Size(95, 34),
            Name = "btnFiltreUygula",
            BackColor = Color.FromArgb(52, 152, 219),
            ForeColor = Color.FromArgb(255, 255, 255),
            FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 10F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleCenter
        };

        btnFiltreTemizle = new Button
        {
            Text = "Temizle",
            Location = new Point(475, 33),
            Size = new Size(95, 34),
            MinimumSize = new Size(95, 34),
            Name = "btnFiltreTemizle",
            BackColor = Color.FromArgb(192, 57, 43),
            ForeColor = Color.FromArgb(255, 255, 255),
            FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 10F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleCenter
        };

        gbFiltrele.Controls.Add(lblFiltreMarka);
        gbFiltrele.Controls.Add(txtFiltreMarka);
        gbFiltrele.Controls.Add(lblFiltreDurum);
        gbFiltrele.Controls.Add(cmbFiltreDurum);
        gbFiltrele.Controls.Add(lblFiltreMaxFiyat);
        gbFiltrele.Controls.Add(txtFiltreMaxFiyat);
        gbFiltrele.Controls.Add(btnFiltreUygula);
        gbFiltrele.Controls.Add(btnFiltreTemizle);

        dgvArabalar = new DataGridView
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            AllowUserToAddRows = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AllowUserToResizeColumns = false,
            ScrollBars = ScrollBars.Vertical,
            AutoGenerateColumns = false,
            ReadOnly = true,
            MultiSelect = false,
            Name = "dgvArabalar"
        };

        // Sağ panel içinde: önce Fill (grid) eklenir, sonra Top (filtre) eklenir ki filtre üstte sabit kalsın, grid kalan alanı doldursun.
        pnlSagArac.Controls.Add(dgvArabalar);
        pnlSagArac.Controls.Add(gbFiltrele);

        tpArabalar.Padding = new Padding(10);
        tpArabalar.Controls.Add(pnlSagArac);
        tpArabalar.Controls.Add(pnlSolArac);

        pnlSolArac.Controls.Add(lblPlaka);
        pnlSolArac.Controls.Add(txtPlaka);
        pnlSolArac.Controls.Add(lblMarka);
        pnlSolArac.Controls.Add(txtMarka);
        pnlSolArac.Controls.Add(lblModel);
        pnlSolArac.Controls.Add(txtModel);
        pnlSolArac.Controls.Add(lblYil);
        pnlSolArac.Controls.Add(txtYil);
        pnlSolArac.Controls.Add(lblGunlukUcret);
        pnlSolArac.Controls.Add(txtGunlukUcret);
        pnlSolArac.Controls.Add(lblDurum);
        pnlSolArac.Controls.Add(cmbDurum);
        pnlSolArac.Controls.Add(btnAracEkle);
        pnlSolArac.Controls.Add(btnAracGuncelle);
        pnlSolArac.Controls.Add(btnAracSil);
        pnlSolArac.Controls.Add(btnAracTemizle);
    }

    private void EnsureDatabaseSchema()
    {
        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            // HATA ÇÖZÜMÜ 1: Eski Odemeler tablosunu fark edip temizleyen sihirli dokunuş
            using var command = new SqlCommand(@"
IF OBJECT_ID(N'dbo.Odemeler', N'U') IS NOT NULL
BEGIN
    IF NOT EXISTS(SELECT * FROM sys.columns WHERE Name = N'Miktar' AND Object_ID = Object_ID(N'dbo.Odemeler'))
    BEGIN
        ALTER TABLE dbo.Odemeler ADD Miktar DECIMAL(18,2) NOT NULL DEFAULT(0);
    END
    IF NOT EXISTS(SELECT * FROM sys.columns WHERE Name = N'OdemeTuru' AND Object_ID = Object_ID(N'dbo.Odemeler'))
    BEGIN
        ALTER TABLE dbo.Odemeler ADD OdemeTuru VARCHAR(50) NULL;
    END
    ELSE
    BEGIN
        ALTER TABLE dbo.Odemeler ALTER COLUMN OdemeTuru VARCHAR(50) NULL;
    END
    IF NOT EXISTS(SELECT * FROM sys.columns WHERE Name = N'OdemeDurumu' AND Object_ID = Object_ID(N'dbo.Odemeler'))
    BEGIN
        ALTER TABLE dbo.Odemeler ADD OdemeDurumu VARCHAR(50) NOT NULL DEFAULT('Bekliyor');
    END
    IF NOT EXISTS(SELECT * FROM sys.columns WHERE Name = N'Tarih' AND Object_ID = Object_ID(N'dbo.Odemeler'))
    BEGIN
        ALTER TABLE dbo.Odemeler ADD Tarih DATETIME NOT NULL DEFAULT(GETDATE());
    END
    IF NOT EXISTS(SELECT * FROM sys.columns WHERE Name = N'KiralamaId' AND Object_ID = Object_ID(N'dbo.Odemeler'))
    BEGIN
        ALTER TABLE dbo.Odemeler ADD KiralamaId INT NULL;
    END
END;

IF OBJECT_ID(N'dbo.Musteriler', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Musteriler (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        TcNo VARCHAR(11) NOT NULL UNIQUE,
        AdSoyad VARCHAR(100) NOT NULL,
        Telefon VARCHAR(15) NOT NULL,
        Email VARCHAR(100) NULL
    );
END;

IF OBJECT_ID(N'dbo.Arabalar', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Arabalar (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        Plaka VARCHAR(20) NOT NULL UNIQUE,
        Marka VARCHAR(50) NOT NULL,
        Model VARCHAR(50) NOT NULL,
        Yil INT NOT NULL,
        GunlukUcret DECIMAL(10,2) NOT NULL,
        Durum VARCHAR(20) NOT NULL
    );
END;

IF OBJECT_ID(N'dbo.Kiralamalar', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Kiralamalar (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        ArabaId INT NOT NULL,
        MusteriId INT NOT NULL,
        AlisTarihi DATETIME NOT NULL,
        TeslimTarihi DATETIME NOT NULL,
        ToplamTutar DECIMAL(18,2) NOT NULL,
        AktifMi BIT NOT NULL DEFAULT 1
    );
END;

IF OBJECT_ID(N'dbo.Odemeler', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Odemeler (
        Id INT IDENTITY(1,1) PRIMARY KEY,
        KiralamaId INT NULL,
        Miktar DECIMAL(18,2) NOT NULL,
        Tarih DATETIME NOT NULL DEFAULT GETDATE(),
        OdemeTuru VARCHAR(50) NULL,
        OdemeDurumu VARCHAR(50) NOT NULL DEFAULT('Bekliyor')
    );
END;", connection);

            command.ExecuteNonQuery();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Veritabanı yapısı hazırlanırken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void ListeleMusteriler()
    {
        try
        {
            if (dgvMusteriler.Columns.Count == 0)
            {
                dgvMusteriler.RowHeadersVisible = false;
                var colId = new DataGridViewTextBoxColumn { DataPropertyName = "Id", Name = "Id", Visible = false };
                var colTc = new DataGridViewTextBoxColumn { DataPropertyName = "TcNo", HeaderText = "T.C. Kimlik No", Name = "TcNo", FillWeight = 85 };
                var colAd = new DataGridViewTextBoxColumn { DataPropertyName = "AdSoyad", HeaderText = "Ad Soyad", Name = "AdSoyad", FillWeight = 110 };
                var colTel = new DataGridViewTextBoxColumn { DataPropertyName = "Telefon", HeaderText = "Telefon", Name = "Telefon", FillWeight = 85 };
                var colMail = new DataGridViewTextBoxColumn { DataPropertyName = "Email", HeaderText = "E-Posta", Name = "Email", FillWeight = 130 };

                dgvMusteriler.Columns.AddRange(new DataGridViewColumn[] { colId, colTc, colAd, colTel, colMail });
            }

            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var command = new SqlCommand("SELECT Id, TcNo, AdSoyad, Telefon, Email FROM Musteriler ORDER BY AdSoyad", connection);
            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            dgvMusteriler.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Müşteriler listelenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnEkle_Click(object? sender, EventArgs e)
    {
        if (string.IsNullOrWhiteSpace(txtTcNo.Text) || string.IsNullOrWhiteSpace(txtAdSoyad.Text) || string.IsNullOrWhiteSpace(txtTelefon.Text))
        {
            MessageBox.Show("T.C. Kimlik No, Ad Soyad ve Telefon alanları zorunludur.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!TcKimlikNoGecerliMi(txtTcNo.Text.Trim()))
        {
            MessageBox.Show("T.C. Kimlik numarası 11 haneli olmalı ve sadece rakam içermelidir.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!TelefonGecerliMi(txtTelefon.Text.Trim()))
        {
            MessageBox.Show("Telefon numarası 10 veya 11 haneli olmalı ve sadece rakam (boşluk/tire olabilir) içermelidir.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdKontrol = new SqlCommand("SELECT COUNT(*) FROM Musteriler WHERE TcNo = @TcNo", connection);
            cmdKontrol.Parameters.AddWithValue("@TcNo", txtTcNo.Text.Trim());
            if (Convert.ToInt32(cmdKontrol.ExecuteScalar()) > 0)
            {
                MessageBox.Show("Bu T.C. Kimlik No ile kayıtlı bir müşteri zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var command = new SqlCommand("INSERT INTO Musteriler (TcNo, AdSoyad, Telefon, Email) VALUES (@TcNo, @AdSoyad, @Telefon, @Email)", connection);
            command.Parameters.AddWithValue("@TcNo", txtTcNo.Text.Trim());
            command.Parameters.AddWithValue("@AdSoyad", txtAdSoyad.Text.Trim());
            command.Parameters.AddWithValue("@Telefon", txtTelefon.Text.Trim());
            command.Parameters.AddWithValue("@Email", string.IsNullOrWhiteSpace(txtEmail.Text) ? (object)DBNull.Value : txtEmail.Text.Trim());
            command.ExecuteNonQuery();

            MessageBox.Show("Müşteri başarıyla eklendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleMusteriAlani();
            ListeleMusteriler();
            GuncelleDashboard();
        }
        catch (SqlException ex) when (ex.Number == 2627 || ex.Number == 2601)
        {
            MessageBox.Show("Bu T.C. Kimlik No ile kayıtlı bir müşteri zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Müşteri eklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private bool TcKimlikNoGecerliMi(string tcNo)
    {
        return !string.IsNullOrWhiteSpace(tcNo) && tcNo.Length == 11 && tcNo.All(char.IsDigit);
    }

    private bool TelefonGecerliMi(string telefon)
    {
        if (string.IsNullOrWhiteSpace(telefon)) return false;
        var temizlenmis = new string(telefon.Where(char.IsDigit).ToArray());
        return temizlenmis.Length == 10 || temizlenmis.Length == 11;
    }

    private void dgvMusteriler_CellClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0) return;
        YukleSeciliMusteriyi();
    }

    private void dgvMusteriler_SelectionChanged(object? sender, EventArgs e)
    {
        if (dgvMusteriler.CurrentRow == null) return;
        YukleSeciliMusteriyi();
    }

    private void YukleSeciliMusteriyi()
    {
        if (dgvMusteriler.CurrentRow == null) return;

        try
        {
            var idCell = dgvMusteriler.CurrentRow.Cells["Id"];
            if (idCell?.Value == null || idCell.Value == DBNull.Value) return;

            secilenMusteriId = Convert.ToInt32(idCell.Value);
            txtTcNo.Text = dgvMusteriler.CurrentRow.Cells["TcNo"].Value?.ToString() ?? string.Empty;
            txtAdSoyad.Text = dgvMusteriler.CurrentRow.Cells["AdSoyad"].Value?.ToString() ?? string.Empty;
            txtTelefon.Text = dgvMusteriler.CurrentRow.Cells["Telefon"].Value?.ToString() ?? string.Empty;
            txtEmail.Text = dgvMusteriler.CurrentRow.Cells["Email"].Value?.ToString() ?? string.Empty;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Seçili müşteri yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnGuncelle_Click(object? sender, EventArgs e)
    {
        if (secilenMusteriId == null)
        {
            MessageBox.Show("Önce bir müşteri seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (string.IsNullOrWhiteSpace(txtTcNo.Text) || string.IsNullOrWhiteSpace(txtAdSoyad.Text) || string.IsNullOrWhiteSpace(txtTelefon.Text))
        {
            MessageBox.Show("T.C. Kimlik No, Ad Soyad ve Telefon alanları zorunludur.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!TcKimlikNoGecerliMi(txtTcNo.Text.Trim()))
        {
            MessageBox.Show("T.C. Kimlik numarası 11 haneli olmalı ve sadece rakam içermelidir.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!TelefonGecerliMi(txtTelefon.Text.Trim()))
        {
            MessageBox.Show("Telefon numarası 10 veya 11 haneli olmalı ve sadece rakam (boşluk/tire olabilir) içermelidir.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdKontrol = new SqlCommand("SELECT COUNT(*) FROM Musteriler WHERE TcNo = @TcNo AND Id <> @Id", connection);
            cmdKontrol.Parameters.AddWithValue("@TcNo", txtTcNo.Text.Trim());
            cmdKontrol.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
            if (Convert.ToInt32(cmdKontrol.ExecuteScalar()) > 0)
            {
                MessageBox.Show("Bu T.C. Kimlik No ile kayıtlı başka bir müşteri zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var command = new SqlCommand("UPDATE Musteriler SET TcNo = @TcNo, AdSoyad = @AdSoyad, Telefon = @Telefon, Email = @Email WHERE Id = @Id", connection);
            command.Parameters.AddWithValue("@TcNo", txtTcNo.Text.Trim());
            command.Parameters.AddWithValue("@AdSoyad", txtAdSoyad.Text.Trim());
            command.Parameters.AddWithValue("@Telefon", txtTelefon.Text.Trim());
            command.Parameters.AddWithValue("@Email", string.IsNullOrWhiteSpace(txtEmail.Text) ? (object)DBNull.Value : txtEmail.Text.Trim());
            command.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
            command.ExecuteNonQuery();

            MessageBox.Show("Müşteri başarıyla güncellendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleMusteriAlani();
            ListeleMusteriler();
            GuncelleDashboard();
        }
        catch (SqlException ex) when (ex.Number == 2627 || ex.Number == 2601)
        {
            MessageBox.Show("Bu T.C. Kimlik No ile kayıtlı başka bir müşteri zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Müşteri güncellenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnSil_Click(object? sender, EventArgs e)
    {
        if (secilenMusteriId == null)
        {
            MessageBox.Show("Önce silinecek bir müşteri seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var result = MessageBox.Show("Seçili müşteriyi silmek istediğinize emin misiniz? \n\nDİKKAT: Bu işlem, müşteriye ait tüm kiralama geçmişini ve ödeme kayıtlarını da silecektir!", "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (result != DialogResult.Yes) return;

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var transaction = connection.BeginTransaction();
            try
            {
                using var cmdAracGuncelle = new SqlCommand("UPDATE Arabalar SET Durum = 'Musait' WHERE Id IN (SELECT ArabaId FROM Kiralamalar WHERE MusteriId = @Id AND AktifMi = 1)", connection, transaction);
                cmdAracGuncelle.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
                cmdAracGuncelle.ExecuteNonQuery();

                using var cmdOdemeler = new SqlCommand("DELETE FROM Odemeler WHERE KiralamaId IN (SELECT Id FROM Kiralamalar WHERE MusteriId = @Id)", connection, transaction);
                cmdOdemeler.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
                cmdOdemeler.ExecuteNonQuery();

                using var cmdKiralamalar = new SqlCommand("DELETE FROM Kiralamalar WHERE MusteriId = @Id", connection, transaction);
                cmdKiralamalar.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
                cmdKiralamalar.ExecuteNonQuery();

                using var command = new SqlCommand("DELETE FROM Musteriler WHERE Id = @Id", connection, transaction);
                command.Parameters.AddWithValue("@Id", secilenMusteriId.Value);
                command.ExecuteNonQuery();

                transaction.Commit();
            }
            catch
            {
                transaction.Rollback();
                throw;
            }

            MessageBox.Show("Müşteri ve ilişkili tüm geçmiş kayıtlar başarıyla silindi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleMusteriAlani();
            ListeleMusteriler();
            ListeleArabalar();
            GuncelleDashboard();
            YukleKiralamaEkranıData();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Müşteri silinirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnTemizle_Click(object? sender, EventArgs e)
    {
        TemizleMusteriAlani();
    }

    private void TemizleMusteriAlani()
    {
        txtTcNo.Clear();
        txtAdSoyad.Clear();
        txtTelefon.Clear();
        txtEmail.Clear();
        secilenMusteriId = null;
        dgvMusteriler.ClearSelection();
    }

    // ARAÇ METODLARI
    private void ListeleArabalar()
    {
        try
        {
            if (dgvArabalar.Columns.Count == 0)
            {
                dgvArabalar.RowHeadersVisible = false;
                var colId = new DataGridViewTextBoxColumn { DataPropertyName = "Id", Name = "Id", Visible = false };
                var colPlaka = new DataGridViewTextBoxColumn { DataPropertyName = "Plaka", HeaderText = "Plaka", Name = "Plaka", FillWeight = 80 };
                var colMarka = new DataGridViewTextBoxColumn { DataPropertyName = "Marka", HeaderText = "Marka", Name = "Marka", FillWeight = 90 };
                var colModel = new DataGridViewTextBoxColumn { DataPropertyName = "Model", HeaderText = "Model", Name = "Model", FillWeight = 90 };
                var colYil = new DataGridViewTextBoxColumn { DataPropertyName = "Yil", HeaderText = "Yıl", Name = "Yil", FillWeight = 50 };
                var colUcret = new DataGridViewTextBoxColumn { DataPropertyName = "GunlukUcret", HeaderText = "Günlük Ücret", Name = "GunlukUcret", FillWeight = 80 };
                var colDurum = new DataGridViewTextBoxColumn { DataPropertyName = "Durum", HeaderText = "Durum", Name = "Durum", FillWeight = 70 };

                dgvArabalar.Columns.AddRange(new DataGridViewColumn[] { colId, colPlaka, colMarka, colModel, colYil, colUcret, colDurum });
            }

            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var command = new SqlCommand("SELECT Id, Plaka, Marka, Model, Yil, GunlukUcret, Durum FROM Arabalar ORDER BY Marka", connection);
            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            dgvArabalar.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Arabalar listelenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnAracEkle_Click(object? sender, EventArgs e)
    {
        if (string.IsNullOrWhiteSpace(txtPlaka.Text) || string.IsNullOrWhiteSpace(txtMarka.Text) || string.IsNullOrWhiteSpace(txtModel.Text) || string.IsNullOrWhiteSpace(txtYil.Text) || string.IsNullOrWhiteSpace(txtGunlukUcret.Text))
        {
            MessageBox.Show("Plaka, Marka, Model, Yıl ve Günlük Ücret alanları zorunludur.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!int.TryParse(txtYil.Text, out var yil) || yil < 1980 || yil > DateTime.Now.Year + 1)
        {
            MessageBox.Show($"Yıl alanı 1980 ile {DateTime.Now.Year + 1} arasında geçerli bir tam sayı olmalıdır.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!decimal.TryParse(txtGunlukUcret.Text, out var gunlukUcret) || gunlukUcret <= 0)
        {
            MessageBox.Show("Günlük Ücret alanı 0'dan büyük geçerli bir sayı olmalıdır.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdKontrol = new SqlCommand("SELECT COUNT(*) FROM Arabalar WHERE Plaka = @Plaka", connection);
            cmdKontrol.Parameters.AddWithValue("@Plaka", txtPlaka.Text.Trim());
            if (Convert.ToInt32(cmdKontrol.ExecuteScalar()) > 0)
            {
                MessageBox.Show("Bu plaka ile kayıtlı bir araç zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var command = new SqlCommand("INSERT INTO Arabalar (Plaka, Marka, Model, Yil, GunlukUcret, Durum) VALUES (@Plaka, @Marka, @Model, @Yil, @GunlukUcret, @Durum)", connection);
            command.Parameters.AddWithValue("@Plaka", txtPlaka.Text.Trim());
            command.Parameters.AddWithValue("@Marka", txtMarka.Text.Trim());
            command.Parameters.AddWithValue("@Model", txtModel.Text.Trim());
            command.Parameters.AddWithValue("@Yil", yil);
            command.Parameters.AddWithValue("@GunlukUcret", gunlukUcret);
            command.Parameters.AddWithValue("@Durum", cmbDurum.SelectedItem?.ToString() ?? "Musait");
            command.ExecuteNonQuery();

            MessageBox.Show("Araç başarıyla eklendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleAracAlani();
            ListeleArabalar();
            GuncelleDashboard();
        }
        catch (SqlException ex) when (ex.Number == 2627 || ex.Number == 2601)
        {
            MessageBox.Show("Bu plaka ile kayıtlı bir araç zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Araç eklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void dgvArabalar_CellClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0) return;
        YukleSeciliAraci();
    }

    private void dgvArabalar_SelectionChanged(object? sender, EventArgs e)
    {
        if (dgvArabalar.CurrentRow == null) return;
        YukleSeciliAraci();
    }

    private void YukleSeciliAraci()
    {
        if (dgvArabalar.CurrentRow == null) return;

        try
        {
            if (dgvArabalar.CurrentRow.Cells["Id"] is not DataGridViewCell idCell) return;
            if (idCell.Value == null || idCell.Value == DBNull.Value) return;

            secilenAracId = Convert.ToInt32(idCell.Value);
            txtPlaka.Text = dgvArabalar.CurrentRow.Cells["Plaka"].Value?.ToString() ?? string.Empty;
            txtMarka.Text = dgvArabalar.CurrentRow.Cells["Marka"].Value?.ToString() ?? string.Empty;
            txtModel.Text = dgvArabalar.CurrentRow.Cells["Model"].Value?.ToString() ?? string.Empty;
            txtYil.Text = dgvArabalar.CurrentRow.Cells["Yil"].Value?.ToString() ?? string.Empty;
            txtGunlukUcret.Text = dgvArabalar.CurrentRow.Cells["GunlukUcret"].Value?.ToString() ?? string.Empty;
            cmbDurum.Text = dgvArabalar.CurrentRow.Cells["Durum"].Value?.ToString() ?? "Musait";
        }
        catch (Exception ex)
        {
            MessageBox.Show("Seçili araç yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnAracGuncelle_Click(object? sender, EventArgs e)
    {
        if (secilenAracId == null)
        {
            MessageBox.Show("Önce bir araç seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (string.IsNullOrWhiteSpace(txtPlaka.Text) || string.IsNullOrWhiteSpace(txtMarka.Text) || string.IsNullOrWhiteSpace(txtModel.Text) || string.IsNullOrWhiteSpace(txtYil.Text) || string.IsNullOrWhiteSpace(txtGunlukUcret.Text))
        {
            MessageBox.Show("Plaka, Marka, Model, Yıl ve Günlük Ücret alanları zorunludur.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!int.TryParse(txtYil.Text, out var yil) || yil < 1980 || yil > DateTime.Now.Year + 1)
        {
            MessageBox.Show($"Yıl alanı 1980 ile {DateTime.Now.Year + 1} arasında geçerli bir tam sayı olmalıdır.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!decimal.TryParse(txtGunlukUcret.Text, out var gunlukUcret) || gunlukUcret <= 0)
        {
            MessageBox.Show("Günlük Ücret alanı 0'dan büyük geçerli bir sayı olmalıdır.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdKontrol = new SqlCommand("SELECT COUNT(*) FROM Arabalar WHERE Plaka = @Plaka AND Id <> @Id", connection);
            cmdKontrol.Parameters.AddWithValue("@Plaka", txtPlaka.Text.Trim());
            cmdKontrol.Parameters.AddWithValue("@Id", secilenAracId.Value);
            if (Convert.ToInt32(cmdKontrol.ExecuteScalar()) > 0)
            {
                MessageBox.Show("Bu plaka ile kayıtlı başka bir araç zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var command = new SqlCommand("UPDATE Arabalar SET Plaka = @Plaka, Marka = @Marka, Model = @Model, Yil = @Yil, GunlukUcret = @GunlukUcret, Durum = @Durum WHERE Id = @Id", connection);
            command.Parameters.AddWithValue("@Plaka", txtPlaka.Text.Trim());
            command.Parameters.AddWithValue("@Marka", txtMarka.Text.Trim());
            command.Parameters.AddWithValue("@Model", txtModel.Text.Trim());
            command.Parameters.AddWithValue("@Yil", yil);
            command.Parameters.AddWithValue("@GunlukUcret", gunlukUcret);
            command.Parameters.AddWithValue("@Durum", cmbDurum.SelectedItem?.ToString() ?? "Musait");
            command.Parameters.AddWithValue("@Id", secilenAracId.Value);
            command.ExecuteNonQuery();

            MessageBox.Show("Araç başarıyla güncellendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleAracAlani();
            ListeleArabalar();
            GuncelleDashboard();
        }
        catch (SqlException ex) when (ex.Number == 2627 || ex.Number == 2601)
        {
            MessageBox.Show("Bu plaka ile kayıtlı başka bir araç zaten var.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Araç güncellenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnAracSil_Click(object? sender, EventArgs e)
    {
        if (secilenAracId == null)
        {
            MessageBox.Show("Önce silinecek bir araç seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var kontrolConnection = new SqlConnection(ConnectionString);
            kontrolConnection.Open();
            using var cmdKontrol = new SqlCommand("SELECT COUNT(*) FROM Kiralamalar WHERE ArabaId = @Id AND AktifMi = 1", kontrolConnection);
            cmdKontrol.Parameters.AddWithValue("@Id", secilenAracId.Value);
            int aktifKiralamaSayisi = Convert.ToInt32(cmdKontrol.ExecuteScalar());

            if (aktifKiralamaSayisi > 0)
            {
                MessageBox.Show("Bu araca ait devam eden (teslim alınmamış) bir kiralama var. Aracı silmeden önce kiralamayı teslim alın.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Araç kontrol edilirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        var result = MessageBox.Show("Seçili aracı silmek istediğinize emin misiniz? \n\nDİKKAT: Bu işlem, araca ait tüm kiralama geçmişini ve ödeme kayıtlarını da silecektir!", "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (result != DialogResult.Yes) return;

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var transaction = connection.BeginTransaction();
            try
            {
                using var cmdOdemeler = new SqlCommand("DELETE FROM Odemeler WHERE KiralamaId IN (SELECT Id FROM Kiralamalar WHERE ArabaId = @Id)", connection, transaction);
                cmdOdemeler.Parameters.AddWithValue("@Id", secilenAracId.Value);
                cmdOdemeler.ExecuteNonQuery();

                using var cmdKiralamalar = new SqlCommand("DELETE FROM Kiralamalar WHERE ArabaId = @Id", connection, transaction);
                cmdKiralamalar.Parameters.AddWithValue("@Id", secilenAracId.Value);
                cmdKiralamalar.ExecuteNonQuery();

                using var command = new SqlCommand("DELETE FROM Arabalar WHERE Id = @Id", connection, transaction);
                command.Parameters.AddWithValue("@Id", secilenAracId.Value);
                command.ExecuteNonQuery();

                transaction.Commit();
            }
            catch
            {
                transaction.Rollback();
                throw;
            }

            MessageBox.Show("Araç ve ilişkili tüm geçmiş kayıtlar başarıyla silindi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TemizleAracAlani();
            ListeleArabalar();
            GuncelleDashboard();
            YukleKiralamaEkranıData();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Araç silinirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnAracTemizle_Click(object? sender, EventArgs e)
    {
        TemizleAracAlani();
    }

    private void TemizleAracAlani()
    {
        txtPlaka.Clear();
        txtMarka.Clear();
        txtModel.Clear();
        txtYil.Clear();
        txtGunlukUcret.Clear();
        cmbDurum.SelectedIndex = 0;
        secilenAracId = null;
        dgvArabalar.ClearSelection();
    }

    // FİLTRELEME
    private void FiltreArabalar()
    {
        try
        {
            string sorgu = "SELECT Id, Plaka, Marka, Model, Yil, GunlukUcret, Durum FROM Arabalar WHERE 1=1";
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();
            using var command = new SqlCommand();
            command.Connection = connection;

            if (!string.IsNullOrWhiteSpace(txtFiltreMarka.Text))
            {
                sorgu += " AND (Marka LIKE @marka OR Model LIKE @marka)";
                command.Parameters.AddWithValue("@marka", "%" + txtFiltreMarka.Text.Trim() + "%");
            }

            if (cmbFiltreDurum.SelectedIndex > 0 && cmbFiltreDurum.SelectedItem?.ToString() != "Tümü")
            {
                sorgu += " AND Durum = @durum";
                command.Parameters.AddWithValue("@durum", cmbFiltreDurum.SelectedItem?.ToString() ?? "Musait");
            }

            if (!string.IsNullOrWhiteSpace(txtFiltreMaxFiyat.Text) && decimal.TryParse(txtFiltreMaxFiyat.Text, out decimal maxFiyat))
            {
                sorgu += " AND GunlukUcret <= @maxFiyat";
                command.Parameters.AddWithValue("@maxFiyat", maxFiyat);
            }

            sorgu += " ORDER BY Marka, Model";
            command.CommandText = sorgu;

            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            if (dgvArabalar.Columns.Count == 0)
            {
                ListeleArabalar();
            }

            dgvArabalar.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Araçlar filtrelenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnFiltreUygula_Click(object? sender, EventArgs e)
    {
        FiltreArabalar();
    }

    private void btnFiltreTemizle_Click(object? sender, EventArgs e)
    {
        try
        {
            txtFiltreMarka.Clear();
            cmbFiltreDurum.SelectedIndex = 0;
            txtFiltreMaxFiyat.Clear();
            ListeleArabalar();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Filtre temizlenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // DASHBOARD
    private void GuncelleDashboard()
    {
        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using (var cmd = new SqlCommand("SELECT COUNT(*) FROM Arabalar", connection))
            {
                lblToplamArac.Text = cmd.ExecuteScalar()?.ToString() ?? "0";
            }

            using (var cmd = new SqlCommand("SELECT COUNT(*) FROM Kiralamalar WHERE AktifMi = 1", connection))
            {
                lblKiradakiArac.Text = cmd.ExecuteScalar()?.ToString() ?? "0";
            }

            using (var cmd = new SqlCommand("SELECT COUNT(*) FROM Musteriler", connection))
            {
                lblToplamMusteri.Text = cmd.ExecuteScalar()?.ToString() ?? "0";
            }

            using (var cmd = new SqlCommand("SELECT ISNULL(SUM(Miktar), 0) FROM Odemeler WHERE OdemeDurumu = 'Ödendi'", connection))
            {
                var result = cmd.ExecuteScalar();
                if (result != null && decimal.TryParse(result.ToString(), out decimal toplam))
                {
                    lblToplamKasa.Text = toplam.ToString("N2") + " TL";
                }
                else
                {
                    lblToplamKasa.Text = "0,00 TL";
                }
            }

            int selectedYear = DateTime.Today.Year;
            if (cmbDashboardYil != null && cmbDashboardYil.SelectedItem != null && int.TryParse(cmbDashboardYil.SelectedItem.ToString(), out var parsedYear))
            {
                selectedYear = parsedYear;
            }

            if (chartAylikKiralamalar != null)
            {
                var series = chartAylikKiralamalar.Series["Kiralama"];
                series.Points.Clear();
                using (var cmd = new SqlCommand(@"SELECT MONTH(AlisTarihi) AS Ay, COUNT(*) AS KiralamaSayisi FROM Kiralamalar WHERE YEAR(AlisTarihi) = @Yil GROUP BY MONTH(AlisTarihi) ORDER BY MONTH(AlisTarihi)", connection))
                {
                    cmd.Parameters.AddWithValue("@Yil", selectedYear);
                    using var adapter = new SqlDataAdapter(cmd);
                    var dt = new DataTable();
                    adapter.Fill(dt);

                    for (int month = 1; month <= 12; month++)
                    {
                        int count = 0;
                        var rows = dt.Select("Ay = " + month);
                        if (rows.Length > 0 && int.TryParse(rows[0]["KiralamaSayisi"]?.ToString(), out var parsedCount))
                        {
                            count = parsedCount;
                        }

                        int pointIndex = series.Points.AddXY(new DateTime(selectedYear, month, 1).ToString("MMM"), count);
                        var point = series.Points[pointIndex];
                        point.Color = Color.FromArgb(16, 185, 129);
                    }
                }
            }

            if (chartAracDurumDagilimi != null)
            {
                var series = chartAracDurumDagilimi.Series["Durum"];
                series.Points.Clear();
                using (var cmd = new SqlCommand("SELECT Durum, COUNT(*) AS Adet FROM Arabalar GROUP BY Durum", connection))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var durum = reader.GetString(0);
                        var adet = reader.GetInt32(1);
                        int pointIndex = series.Points.AddXY(durum, adet);
                        var point = series.Points[pointIndex];
                        point.Label = adet.ToString();
                        string durumKey = durum.Trim().ToLowerInvariant();
                        point.LegendText = $"{durum} ({adet})";
                        point.Color = durumKey switch
                        {
                            "müsait" or "musait" => Color.FromArgb(16, 185, 129),
                            "kirada" or "kiralanan" => Color.FromArgb(37, 99, 235),
                            "bakımda" or "bakimda" => Color.FromArgb(234, 179, 8),
                            "sigortada" => Color.FromArgb(239, 68, 68),
                            _ => Color.FromArgb(107, 114, 128)
                        };
                    }
                }
            }

            if (dgvSonKiralamalar != null)
            {
                if (dgvSonKiralamalar.Columns.Count == 0)
                {
                    dgvSonKiralamalar.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Musteri", HeaderText = "Müşteri", Name = "Musteri", FillWeight = 120 });
                    dgvSonKiralamalar.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Arac", HeaderText = "Araç", Name = "Arac", FillWeight = 120 });
                    dgvSonKiralamalar.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Baslangic", HeaderText = "Başlangıç", Name = "Baslangic", FillWeight = 80 });
                    dgvSonKiralamalar.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Bitis", HeaderText = "Bitiş", Name = "Bitis", FillWeight = 80 });
                    dgvSonKiralamalar.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Durum", HeaderText = "Durum", Name = "Durum", FillWeight = 80 });
                }

                using (var cmd = new SqlCommand(@"SELECT TOP 5 m.AdSoyad AS Musteri, a.Marka + ' ' + a.Model AS Arac, FORMAT(k.AlisTarihi, 'dd.MM.yyyy') AS Baslangic, FORMAT(k.TeslimTarihi, 'dd.MM.yyyy') AS Bitis, CASE WHEN k.AktifMi = 1 THEN 'Devam Ediyor' ELSE 'Tamamlandı' END AS Durum FROM Kiralamalar k LEFT JOIN Musteriler m ON k.MusteriId = m.Id LEFT JOIN Arabalar a ON k.ArabaId = a.Id ORDER BY k.AlisTarihi DESC", connection))
                using (var adapter = new SqlDataAdapter(cmd))
                {
                    var table = new DataTable();
                    adapter.Fill(table);
                    dgvSonKiralamalar.DataSource = table;
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Dashboard verileri yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // TEMA GÜNCELLEME
    private void ApplyModernTheme()
    {
        Color darkBg = Color.FromArgb(15, 23, 42);
        Color cardBg = Color.FromArgb(30, 41, 59);
        Color emeraldGreen = Color.FromArgb(16, 185, 129);
        Color textColor = Color.FromArgb(240, 242, 245);
        Color inputBg = Color.FromArgb(15, 23, 42);
        Color dangerRed = Color.FromArgb(190, 24, 93);

        this.BackColor = darkBg;
        this.ForeColor = textColor;

        StyleControls(this.Controls, darkBg, cardBg, emeraldGreen, textColor, inputBg, dangerRed);

        StyleDataGridView(dgvArabalar, darkBg, cardBg, emeraldGreen, textColor);

        if (Controls.Find("dgvMusteriler", true).FirstOrDefault() is DataGridView dgvMusteriler)
        {
            StyleDataGridView(dgvMusteriler, darkBg, cardBg, emeraldGreen, textColor);
        }

        if (dgvKiralamalar != null)
        {
            StyleDataGridView(dgvKiralamalar, darkBg, cardBg, emeraldGreen, textColor);
        }

        if (dgvOdemeler != null)
        {
            StyleDataGridView(dgvOdemeler, darkBg, cardBg, emeraldGreen, textColor);
        }

        if (pnlSidebar != null)
        {
            pnlSidebar.BackColor = Color.FromArgb(15, 23, 42);
        }

        if (tabDashboard != null)
        {
            tabDashboard.BackColor = Color.FromArgb(15, 23, 42);
        }

        if (pnlToplamArac != null)
        {
            pnlToplamArac.BackColor = Color.FromArgb(37, 99, 235);
            pnlToplamArac.Tag = Color.FromArgb(37, 99, 235);
        }

        if (pnlKiradakiArac != null)
        {
            pnlKiradakiArac.BackColor = Color.FromArgb(217, 119, 6);
            pnlKiradakiArac.Tag = Color.FromArgb(217, 119, 6);
        }

        if (pnlToplamMusteri != null)
        {
            pnlToplamMusteri.BackColor = Color.FromArgb(16, 185, 129);
            pnlToplamMusteri.Tag = Color.FromArgb(16, 185, 129);
        }

        if (pnlToplamKasa != null)
        {
            pnlToplamKasa.BackColor = Color.FromArgb(147, 51, 234);
            pnlToplamKasa.Tag = Color.FromArgb(147, 51, 234);
        }
    }

    private void StyleControls(Control.ControlCollection controls, Color darkBg, Color cardBg, Color emeraldGreen, Color textColor, Color inputBg, Color dangerRed)
    {
        foreach (Control c in controls)
        {
            if (c is Panel || c is GroupBox || c is TabPage)
            {
                c.BackColor = cardBg;
                c.ForeColor = textColor;
            }
            else if (c is TextBox txt)
            {
                txt.BackColor = inputBg;
                txt.ForeColor = Color.White;
                txt.BorderStyle = BorderStyle.FixedSingle;
                txt.Padding = new Padding(6);
                txt.Font = new Font("Segoe UI", 9.5f);
                txt.Margin = new Padding(0, 0, 0, 8);
            }
            else if (c is ComboBox cb)
            {
                cb.BackColor = inputBg;
                cb.ForeColor = Color.White;
                cb.FlatStyle = FlatStyle.Flat;
                cb.Font = new Font("Segoe UI", 9.5f);
                cb.Padding = new Padding(6);
                cb.Margin = new Padding(0, 0, 0, 8);
            }
            else if (c is Button btn)
            {
                btn.FlatStyle = FlatStyle.Flat;
                btn.FlatAppearance.BorderSize = 0;
                btn.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                btn.Cursor = Cursors.Hand;
                btn.Padding = new Padding(0, 6, 0, 6);
                btn.Margin = new Padding(0, 0, 0, 8);
                btn.UseVisualStyleBackColor = false;

                string buttonText = btn.Text.ToLower();
                bool danger = buttonText.Contains("sil") || buttonText.Contains("temizle") || buttonText.Contains("clear");
                var baseColor = danger ? dangerRed : emeraldGreen;
                var hoverColor = danger ? Color.FromArgb(244, 63, 94) : Color.FromArgb(5, 150, 105);
                btn.BackColor = baseColor;
                btn.ForeColor = Color.White;
                btn.FlatAppearance.MouseOverBackColor = hoverColor;
                btn.FlatAppearance.MouseDownBackColor = Color.FromArgb(22, 101, 52);
            }
            else if (c is TabControl tab)
            {
                tab.BackColor = cardBg;
                tab.ForeColor = textColor;
            }

            if (c.HasChildren)
            {
                StyleControls(c.Controls, darkBg, cardBg, emeraldGreen, textColor, inputBg, dangerRed);
            }
        }
    }

    private void StyleDataGridView(DataGridView dgv, Color darkBg, Color cardBg, Color emeraldGreen, Color textColor)
    {
        if (dgv == null) return;

        dgv.BackgroundColor = darkBg;
        dgv.BorderStyle = BorderStyle.None;
        dgv.EnableHeadersVisualStyles = false;
        dgv.RowTemplate.Height = 42;

        dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
        dgv.ColumnHeadersHeight = 40;
        dgv.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(15, 23, 42);
        dgv.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
        dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        dgv.ColumnHeadersDefaultCellStyle.Padding = new Padding(0, 5, 0, 5);

        dgv.RowsDefaultCellStyle.BackColor = Color.FromArgb(28, 32, 38);
        dgv.RowsDefaultCellStyle.ForeColor = textColor;
        dgv.RowsDefaultCellStyle.SelectionBackColor = emeraldGreen;
        dgv.RowsDefaultCellStyle.SelectionForeColor = Color.White;
        dgv.RowsDefaultCellStyle.Padding = new Padding(6, 4, 6, 4);
        dgv.AlternatingRowsDefaultCellStyle.BackColor = cardBg;
        dgv.AlternatingRowsDefaultCellStyle.ForeColor = textColor;

        dgv.DefaultCellStyle.SelectionBackColor = emeraldGreen;
        dgv.DefaultCellStyle.SelectionForeColor = Color.White;
        dgv.DefaultCellStyle.Padding = new Padding(6, 4, 6, 4);

        dgv.GridColor = Color.FromArgb(45, 50, 60);
        dgv.CellFormatting -= DataGridView_CellFormatting;
        dgv.CellFormatting += DataGridView_CellFormatting;
    }

    private void DataGridView_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
        if (e.Value is not string value) return;

        if (e.ColumnIndex >= 0 && ((DataGridView)sender!).Columns[e.ColumnIndex].Name.Equals("Durum", StringComparison.OrdinalIgnoreCase))
        {
            if (value.Contains("Musait", StringComparison.OrdinalIgnoreCase) || value.Contains("Tamamlandı", StringComparison.OrdinalIgnoreCase))
            {
                e.CellStyle.ForeColor = Color.FromArgb(74, 222, 128);
                e.CellStyle.SelectionForeColor = Color.White;
                e.CellStyle.BackColor = Color.FromArgb(20, 83, 45);
                e.CellStyle.SelectionBackColor = Color.FromArgb(22, 163, 74);
                e.CellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            }
            else if (value.Contains("Kirada", StringComparison.OrdinalIgnoreCase) || value.Contains("Devam Ediyor", StringComparison.OrdinalIgnoreCase))
            {
                e.CellStyle.ForeColor = Color.FromArgb(251, 146, 60);
                e.CellStyle.SelectionForeColor = Color.White;
                e.CellStyle.BackColor = Color.FromArgb(120, 53, 15);
                e.CellStyle.SelectionBackColor = Color.FromArgb(185, 28, 28);
                e.CellStyle.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            }
        }
    }

    // KİRALAMA*******************************************
    private void YukleKiralamaEkranıData()
    {
        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdMusteri = new SqlCommand("SELECT Id, AdSoyad + ' (' + TcNo + ')' AS Gösterim FROM Musteriler ORDER BY AdSoyad", connection);
            using var daM = new SqlDataAdapter(cmdMusteri);
            var dtM = new DataTable();
            daM.Fill(dtM);
            cmbKiralamaMusteri.DataSource = dtM;
            cmbKiralamaMusteri.DisplayMember = "Gösterim";
            cmbKiralamaMusteri.ValueMember = "Id";

            using var cmdArac = new SqlCommand("SELECT Id, Marka + ' ' + Model + ' [' + Plaka + '] - ' + CAST(GunlukUcret AS VARCHAR) + ' TL' AS Gösterim, GunlukUcret FROM Arabalar WHERE Durum = 'Musait'", connection);
            using var daA = new SqlDataAdapter(cmdArac);
            var dtA = new DataTable();
            daA.Fill(dtA);
            cmbKiralamaArac.DataSource = dtA;
            cmbKiralamaArac.DisplayMember = "Gösterim";
            cmbKiralamaArac.ValueMember = "Id";

            ListeleKiralamalar();
        }
        catch { }
    }

    private void YukleOdemelerData()
    {
        try
        {
            if (dgvOdemeler.Columns.Count == 0)
            {
                dgvOdemeler.RowHeadersVisible = false;
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "OdemeId", Name = "OdemeId", Visible = false });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "MusteriAdSoyad", HeaderText = "Müşteri", Name = "MusteriAdSoyad", FillWeight = 120 });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "AracPlaka", HeaderText = "Araç Plaka", Name = "AracPlaka", FillWeight = 90 });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "Tutar", HeaderText = "Tutar", Name = "Tutar", FillWeight = 80, DefaultCellStyle = new DataGridViewCellStyle { Format = "#,##0.00 TL" } });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "OdemeTarihi", HeaderText = "Ödeme Tarihi", Name = "OdemeTarihi", FillWeight = 90, DefaultCellStyle = new DataGridViewCellStyle { Format = "dd.MM.yyyy" } });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "OdemeTuru", HeaderText = "Ödeme Türü", Name = "OdemeTuru", FillWeight = 90 });
                dgvOdemeler.Columns.Add(new DataGridViewTextBoxColumn { DataPropertyName = "OdemeDurumu", HeaderText = "Ödeme Durumu", Name = "OdemeDurumu", FillWeight = 90 });
            }

            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            string query = @"
SELECT o.Id AS OdemeId,
       m.AdSoyad AS MusteriAdSoyad,
       a.Plaka AS AracPlaka,
       o.Miktar AS Tutar,
       o.Tarih AS OdemeTarihi,
       ISNULL(o.OdemeTuru, '') AS OdemeTuru,
       o.OdemeDurumu AS OdemeDurumu
FROM Odemeler o
LEFT JOIN Kiralamalar k ON o.KiralamaId = k.Id
LEFT JOIN Musteriler m ON k.MusteriId = m.Id
LEFT JOIN Arabalar a ON k.ArabaId = a.Id
WHERE o.Tarih >= @baslangic AND o.Tarih < DATEADD(day, 1, @bitis)";

            if (!string.IsNullOrWhiteSpace(txtOdemArama.Text))
            {
                query += " AND (m.AdSoyad LIKE @arama OR a.Plaka LIKE @arama)";
            }

            query += " ORDER BY o.Tarih DESC";

            using var command = new SqlCommand(query, connection);
            command.Parameters.AddWithValue("@baslangic", dtpOdemBaslangic.Value.Date);
            command.Parameters.AddWithValue("@bitis", dtpOdemBitis.Value.Date);
            if (!string.IsNullOrWhiteSpace(txtOdemArama.Text))
            {
                command.Parameters.AddWithValue("@arama", "%" + txtOdemArama.Text.Trim() + "%");
            }

            using var adapter = new SqlDataAdapter(command);
            var table = new DataTable();
            adapter.Fill(table);

            dgvOdemeler.DataSource = table;

            decimal toplamTahsilat = 0;
            if (table.Rows.Count > 0)
            {
                toplamTahsilat = table.AsEnumerable()
                    .Where(row => string.Equals(row.Field<string>("OdemeDurumu"), "Ödendi", StringComparison.OrdinalIgnoreCase))
                    .Sum(row => row.Field<decimal>("Tutar"));
            }

            lblToplamTahsilat.Text = $"Toplam Tahsilat: {toplamTahsilat:N2} TL";
        }
        catch (Exception ex)
        {
            MessageBox.Show("Ödemeler yüklenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void btnOdemeyiOnayla_Click(object? sender, EventArgs e)
    {
        if (dgvOdemeler.CurrentRow == null)
        {
            MessageBox.Show("Lütfen onaylamak için bir ödeme seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (cmbOdemeTuru.SelectedItem == null)
        {
            MessageBox.Show("Lütfen bir ödeme türü seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var odemeDurumu = dgvOdemeler.CurrentRow.Cells["OdemeDurumu"]?.Value?.ToString();
        if (!string.IsNullOrWhiteSpace(odemeDurumu) && odemeDurumu.Equals("Ödendi", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show("Seçili ödeme zaten onaylanmış.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var odemeIdValue = dgvOdemeler.CurrentRow.Cells["OdemeId"]?.Value;
        if (odemeIdValue == null || odemeIdValue == DBNull.Value)
        {
            MessageBox.Show("Seçili ödeme kaydı geçersiz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        int odemeId = Convert.ToInt32(odemeIdValue);
        string odemeTuru = cmbOdemeTuru.SelectedItem.ToString() ?? "Nakit";

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var command = new SqlCommand("UPDATE Odemeler SET OdemeTuru = @odemeTuru, OdemeDurumu = 'Ödendi' WHERE Id = @id", connection);
            command.Parameters.AddWithValue("@odemeTuru", odemeTuru);
            command.Parameters.AddWithValue("@id", odemeId);
            int affected = command.ExecuteNonQuery();

            if (affected > 0)
            {
                MessageBox.Show("Ödeme onaylandı ve kasaya işlendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                GuncelleDashboard();
                YukleOdemelerData();
            }
            else
            {
                MessageBox.Show("Ödeme güncellenemedi. Lütfen tekrar deneyin.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Ödeme onaylanırken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void HesaplaKiralamaTutari()
    {
        if (cmbKiralamaArac.SelectedItem is DataRowView row)
        {
            decimal gunlukUcret = Convert.ToDecimal(row["GunlukUcret"]);
            TimeSpan fark = dtpTeslimTarihi.Value.Date - dtpAlisTarihi.Value.Date;
            int gun = fark.Days <= 0 ? 1 : fark.Days;

            decimal toplam = gun * gunlukUcret;
            lblToplamTutarGoster.Text = toplam.ToString("N2") + " TL";
        }
    }

    private void ListeleKiralamalar()
    {
        try
        {
            if (dgvKiralamalar.Columns.Count == 0)
            {
                dgvKiralamalar.RowHeadersVisible = false;

                var colId = new DataGridViewTextBoxColumn { DataPropertyName = "Id", Name = "Id", Visible = false };
                var colArabaId = new DataGridViewTextBoxColumn { DataPropertyName = "ArabaId", Name = "ArabaId", Visible = false };
                var colMusteri = new DataGridViewTextBoxColumn { DataPropertyName = "Müşteri", HeaderText = "Müşteri", Name = "Müşteri", FillWeight = 110 };
                var colArac = new DataGridViewTextBoxColumn { DataPropertyName = "Araç", HeaderText = "Araç", Name = "Araç", FillWeight = 100 };
                var colPlaka = new DataGridViewTextBoxColumn { DataPropertyName = "Plaka", HeaderText = "Plaka", Name = "Plaka", FillWeight = 80 };

                var colAlis = new DataGridViewTextBoxColumn
                {
                    DataPropertyName = "AlisTarihi",
                    HeaderText = "Alış Tarihi",
                    Name = "AlisTarihi",
                    FillWeight = 85,
                    DefaultCellStyle = new DataGridViewCellStyle { Format = "dd.MM.yyyy" }
                };

                var colTeslim = new DataGridViewTextBoxColumn
                {
                    DataPropertyName = "TeslimTarihi",
                    HeaderText = "Teslim Tarihi",
                    Name = "TeslimTarihi",
                    FillWeight = 85,
                    DefaultCellStyle = new DataGridViewCellStyle { Format = "dd.MM.yyyy" }
                };

                var colTutar = new DataGridViewTextBoxColumn
                {
                    DataPropertyName = "ToplamTutar",
                    HeaderText = "Toplam Tutar",
                    Name = "ToplamTutar",
                    FillWeight = 90,
                    DefaultCellStyle = new DataGridViewCellStyle { Format = "#,##0.00 TL" }
                };

                var colDurum = new DataGridViewTextBoxColumn { DataPropertyName = "Durum", HeaderText = "Durum", Name = "Durum", FillWeight = 80 };

                dgvKiralamalar.Columns.AddRange(new DataGridViewColumn[] { colId, colArabaId, colMusteri, colArac, colPlaka, colAlis, colTeslim, colTutar, colDurum });
            }

            using var connection = new SqlConnection(ConnectionString);
            connection.Open();
            string sql = @"
            SELECT k.Id, k.ArabaId, m.AdSoyad AS [Müşteri], (a.Marka + ' ' + a.Model) AS [Araç], a.Plaka, 
                   k.AlisTarihi, k.TeslimTarihi, k.ToplamTutar, 
                   CASE WHEN k.AktifMi = 1 THEN 'Devam Ediyor' ELSE 'Tamamlandı' END AS [Durum]
            FROM Kiralamalar k
            INNER JOIN Musteriler m ON k.MusteriId = m.Id
            INNER JOIN Arabalar a ON k.ArabaId = a.Id
            ORDER BY k.AktifMi DESC, k.Id DESC";

            using var adapter = new SqlDataAdapter(sql, connection);
            var table = new DataTable();
            adapter.Fill(table);

            dgvKiralamalar.DataSource = table;
        }
        catch (Exception ex)
        {
            MessageBox.Show("Kiralamalar listelenirken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    // ARACI KİRALA
    private void btnKirala_Click(object? sender, EventArgs e)
    {
        if (cmbKiralamaMusteri.SelectedValue == null || cmbKiralamaArac.SelectedValue == null)
        {
            MessageBox.Show("Lütfen müşteri ve araç seçiniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (dtpTeslimTarihi.Value.Date < dtpAlisTarihi.Value.Date)
        {
            MessageBox.Show("Teslim tarihi, alış tarihinden küçük olamaz.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        int musteriId = Convert.ToInt32(cmbKiralamaMusteri.SelectedValue);
        int arabaId = Convert.ToInt32(cmbKiralamaArac.SelectedValue);
        
        decimal tutar = 0;
        if (cmbKiralamaArac.SelectedItem is DataRowView row)
        {
            decimal gunlukUcret = Convert.ToDecimal(row["GunlukUcret"]);
            TimeSpan fark = dtpTeslimTarihi.Value.Date - dtpAlisTarihi.Value.Date;
            int gun = fark.Days <= 0 ? 1 : fark.Days;
            tutar = gun * gunlukUcret;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            // Aynı araç için seçilen tarih aralığıyla çakışan aktif bir kiralama var mı kontrol et.
            // (İki tarih aralığı, biri diğerinin bittiği yerde başlamadıkça çakışır.)
            using var cmdCakisma = new SqlCommand(@"
            SELECT COUNT(*) FROM Kiralamalar 
            WHERE ArabaId = @arabaId AND AktifMi = 1 
            AND AlisTarihi < @teslim AND TeslimTarihi > @alis", connection);
            cmdCakisma.Parameters.AddWithValue("@arabaId", arabaId);
            cmdCakisma.Parameters.AddWithValue("@alis", dtpAlisTarihi.Value.Date);
            cmdCakisma.Parameters.AddWithValue("@teslim", dtpTeslimTarihi.Value.Date);
            int cakismaSayisi = Convert.ToInt32(cmdCakisma.ExecuteScalar());

            if (cakismaSayisi > 0)
            {
                MessageBox.Show("Bu araç, seçtiğiniz tarih aralığında zaten kiralanmış veya rezerve edilmiş. Lütfen başka bir tarih ya da araç seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var transaction = connection.BeginTransaction();
            try
            {
                using var cmd = new SqlCommand(@"
                INSERT INTO Kiralamalar (ArabaId, MusteriId, AlisTarihi, TeslimTarihi, ToplamTutar, AktifMi) 
                VALUES (@arabaId, @musteriId, @alis, @teslim, @tutar, 1);", connection, transaction);

                cmd.Parameters.AddWithValue("@arabaId", arabaId);
                cmd.Parameters.AddWithValue("@musteriId", musteriId);
                cmd.Parameters.AddWithValue("@alis", dtpAlisTarihi.Value);
                cmd.Parameters.AddWithValue("@teslim", dtpTeslimTarihi.Value);
                cmd.Parameters.AddWithValue("@tutar", tutar);
                cmd.ExecuteNonQuery();

                using var cmdArac = new SqlCommand("UPDATE Arabalar SET Durum = 'Kirada' WHERE Id = @arabaId", connection, transaction);
                cmdArac.Parameters.AddWithValue("@arabaId", arabaId);
                cmdArac.ExecuteNonQuery();

                transaction.Commit();
            }
            catch
            {
                transaction.Rollback();
                throw;
            }

            MessageBox.Show("Kiralama işlemi başarıyla oluşturuldu! Araç teslim alındığında para kasaya eklenecektir.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);

            YukleKiralamaEkranıData();
            ListeleArabalar();
            GuncelleDashboard();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Hata: " + ex.Message);
        }
    }

    // ARACI TESLİM AL
    private void btnTeslimAl_Click(object? sender, EventArgs e)
    {
        if (secilenKiralamaId == null || secilenKiralamaAracId == null)
        {
            MessageBox.Show("Lütfen tablodan tamamlanacak bir kiralama seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            using var connection = new SqlConnection(ConnectionString);
            connection.Open();

            using var cmdAktif = new SqlCommand("SELECT AktifMi FROM Kiralamalar WHERE Id = @kId", connection);
            cmdAktif.Parameters.AddWithValue("@kId", secilenKiralamaId.Value);
            var aktifResult = cmdAktif.ExecuteScalar();
            if (aktifResult == null)
            {
                MessageBox.Show("Seçili kiralama kaydı bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            bool aktifMi = aktifResult is bool b && b;
            if (!aktifMi)
            {
                MessageBox.Show("Seçili kiralama zaten tamamlandı. Tekrar ödeme eklenemez.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (dgvKiralamalar.CurrentRow != null)
            {
                var durumValue = dgvKiralamalar.CurrentRow.Cells["Durum"]?.Value?.ToString();
                if (!string.IsNullOrWhiteSpace(durumValue) && durumValue.Equals("Tamamlandı", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Seçili kiralama zaten tamamlandı. Tekrar ödeme eklenemez.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            using var transaction = connection.BeginTransaction();
            decimal toplamTutar;
            try
            {
                using var cmdFiyat = new SqlCommand("SELECT ToplamTutar FROM Kiralamalar WHERE Id = @kId", connection, transaction);
                cmdFiyat.Parameters.AddWithValue("@kId", secilenKiralamaId.Value);
                toplamTutar = Convert.ToDecimal(cmdFiyat.ExecuteScalar());

                using var cmd = new SqlCommand("UPDATE Kiralamalar SET AktifMi = 0 WHERE Id = @kId", connection, transaction);
                cmd.Parameters.AddWithValue("@kId", secilenKiralamaId.Value);
                cmd.ExecuteNonQuery();

                using var cmdArac = new SqlCommand("UPDATE Arabalar SET Durum = 'Musait' WHERE Id = @aracId", connection, transaction);
                cmdArac.Parameters.AddWithValue("@aracId", secilenKiralamaAracId.Value);
                cmdArac.ExecuteNonQuery();

                using var cmdOdeme = new SqlCommand("INSERT INTO Odemeler (KiralamaId, Miktar, Tarih, OdemeTuru, OdemeDurumu) VALUES (@kId, @miktar, GETDATE(), NULL, 'Bekliyor')", connection, transaction);
                cmdOdeme.Parameters.AddWithValue("@kId", secilenKiralamaId.Value);
                cmdOdeme.Parameters.AddWithValue("@miktar", toplamTutar);
                cmdOdeme.ExecuteNonQuery();

                transaction.Commit();
            }
            catch
            {
                transaction.Rollback();
                throw;
            }

            MessageBox.Show("Araç başarıyla teslim alındı. Ödeme Bekliyor durumuna alındı, kasaya henüz eklenmedi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);

            secilenKiralamaId = null;
            secilenKiralamaAracId = null;

            YukleKiralamaEkranıData();
            ListeleArabalar();
            GuncelleDashboard();
            YukleOdemelerData();
        }
        catch (Exception ex)
        {
            MessageBox.Show("Hata: " + ex.Message);
        }
    }

    private void dgvKiralamalar_CellClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex >= 0 && dgvKiralamalar.CurrentRow != null)
        {
            var cellId = dgvKiralamalar.CurrentRow.Cells["Id"]?.Value;
            var cellArabaId = dgvKiralamalar.CurrentRow.Cells["ArabaId"]?.Value;

            if (cellId != null && cellId != DBNull.Value && cellArabaId != null && cellArabaId != DBNull.Value)
            {
                secilenKiralamaId = Convert.ToInt32(cellId);
                secilenKiralamaAracId = Convert.ToInt32(cellArabaId);
            }
        }
    }

    private void dgvKiralamalar_SelectionChanged(object? sender, EventArgs e)
    {
        if (dgvKiralamalar.CurrentRow == null)
        {
            secilenKiralamaId = null;
            secilenKiralamaAracId = null;
            return;
        }

        var cellId = dgvKiralamalar.CurrentRow.Cells["Id"]?.Value;
        var cellArabaId = dgvKiralamalar.CurrentRow.Cells["ArabaId"]?.Value;

        if (cellId != null && cellId != DBNull.Value && cellArabaId != null && cellArabaId != DBNull.Value)
        {
            secilenKiralamaId = Convert.ToInt32(cellId);
            secilenKiralamaAracId = Convert.ToInt32(cellArabaId);
        }
        else
        {
            secilenKiralamaId = null;
            secilenKiralamaAracId = null;
        }
    }

    private void InitializePrintingComponents()
    {
        printDocument = new PrintDocument();
        printDocument.PrintPage += PrintDocument_PrintPage;

        printPreviewDialog = new PrintPreviewDialog
        {
            Document = printDocument,
            Width = 900,
            Height = 700,
            StartPosition = FormStartPosition.CenterParent
        };
    }

    private void btnYazdir_Click(object? sender, EventArgs e)
    {
        if (secilenKiralamaId == null)
        {
            MessageBox.Show("Lütfen önce kiralama tablosundan bir kayıt seçiniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (printPreviewDialog == null || printDocument == null)
        {
            MessageBox.Show("Yazdırma sistemini başlatırken hata oluştu.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        try
        {
            printPreviewDialog.Document = printDocument;
            printPreviewDialog.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Yazdırma önizlemesi açılırken hata oluştu: " + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
     //YAZDIRMA PDF****************************
    private void PrintDocument_PrintPage(object? sender, PrintPageEventArgs e)
{
    if (secilenKiralamaId == null)
    {
        e.HasMorePages = false;
        return;
    }

    using var fontTitle = new Font("Arial", 17F, FontStyle.Bold);
    using var fontSection = new Font("Arial", 11F, FontStyle.Bold);
    using var fontBody = new Font("Arial", 9.5F, FontStyle.Regular);
    using var fontBodyBold = new Font("Arial", 9.5F, FontStyle.Bold);
    using var fontSmall = new Font("Arial", 8.5F, FontStyle.Regular);

    var blackBrush = Brushes.Black;
    var blueBrush = new SolidBrush(Color.FromArgb(31, 78, 121));

    int left = e.MarginBounds.Left;
    int right = e.MarginBounds.Right;
    int width = e.MarginBounds.Width;
    int y = e.MarginBounds.Top;

    using var connection = new SqlConnection(ConnectionString);
    connection.Open();

    var query = @"
        SELECT k.Id, k.ArabaId, k.AktifMi, k.AlisTarihi, k.TeslimTarihi, k.ToplamTutar,
               m.AdSoyad, m.TcNo, m.Telefon, m.Email,
               a.Marka, a.Model, a.Plaka, a.Yil, a.GunlukUcret
        FROM Kiralamalar k
        INNER JOIN Musteriler m ON k.MusteriId = m.Id
        INNER JOIN Arabalar a ON k.ArabaId = a.Id
        WHERE k.Id = @kId";

    using var cmd = new SqlCommand(query, connection);
    cmd.Parameters.AddWithValue("@kId", secilenKiralamaId.Value);

    using var reader = cmd.ExecuteReader();

    if (!reader.Read())
    {
        MessageBox.Show(
            "Seçilen kiralama kaydı bulunamadı.",
            "Hata",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);

        e.HasMorePages = false;
        return;
    }

    string musteri = reader["AdSoyad"]?.ToString() ?? "-";
    string tcNo = reader["TcNo"]?.ToString() ?? "-";
    string telefon = reader["Telefon"]?.ToString() ?? "-";
    string email = reader["Email"]?.ToString() ?? "-";

    string arac = reader["Marka"]?.ToString() ?? "-";
    string model = reader["Model"]?.ToString() ?? "-";
    string plaka = reader["Plaka"]?.ToString() ?? "-";
    string yil = reader["Yil"]?.ToString() ?? "-";

    decimal gunlukUcret = Convert.ToDecimal(reader["GunlukUcret"]);
    decimal toplamTutar = Convert.ToDecimal(reader["ToplamTutar"]);

    DateTime alisTarihi = reader["AlisTarihi"] is DateTime dt1
        ? dt1
        : DateTime.MinValue;

    DateTime teslimTarihi = reader["TeslimTarihi"] is DateTime dt2
        ? dt2
        : DateTime.MinValue;

    bool aktifMi = reader["AktifMi"] is bool b && b;

    e.Graphics.DrawString(
        "ARAÇ KİRALAMA SÖZLEŞMESİ / MAKBUZ",
        fontTitle,
        blackBrush,
        left,
        y);

    y += 38;

    using (var linePen = new Pen(Color.FromArgb(80, 80, 80), 1))
    {
        e.Graphics.DrawLine(linePen, left, y, right, y);
    }

    y += 25;

    e.Graphics.DrawString(
        "MÜŞTERİ BİLGİLERİ",
        fontSection,
        blueBrush,
        left,
        y);

    y += 24;

    DrawPrintLine(e.Graphics, "Ad Soyad", musteri, left, ref y, fontBody, fontBodyBold);
    DrawPrintLine(e.Graphics, "T.C. No", tcNo, left, ref y, fontBody, fontBodyBold);
    DrawPrintLine(e.Graphics, "Telefon", telefon, left, ref y, fontBody, fontBodyBold);
    DrawPrintLine(e.Graphics, "E-posta", email, left, ref y, fontBody, fontBodyBold);

    y += 18;
    e.Graphics.DrawString(
        "ARAÇ BİLGİLERİ",
        fontSection,
        blueBrush,
        left,
        y);

    y += 24;

    DrawPrintLine(
        e.Graphics,
        "Marka / Model",
        arac + " " + model,
        left,
        ref y,
        fontBody,
        fontBodyBold);

    DrawPrintLine(e.Graphics, "Plaka", plaka, left, ref y, fontBody, fontBodyBold);
    DrawPrintLine(e.Graphics, "Yıl", yil, left, ref y, fontBody, fontBodyBold);
    DrawPrintLine(
        e.Graphics,
        "Günlük Ücret",
        gunlukUcret.ToString("N2") + " TL",
        left,
        ref y,
        fontBody,
        fontBodyBold);

    y += 18;

    e.Graphics.DrawString(
        "KİRALAMA DETAYLARI",
        fontSection,
        blueBrush,
        left,
        y);

    y += 24;

    DrawPrintLine(
        e.Graphics,
        "Alış Tarihi",
        alisTarihi.ToString("dd.MM.yyyy"),
        left,
        ref y,
        fontBody,
        fontBodyBold);

    DrawPrintLine(
        e.Graphics,
        "Teslim Tarihi",
        teslimTarihi.ToString("dd.MM.yyyy"),
        left,
        ref y,
        fontBody,
        fontBodyBold);

    DrawPrintLine(
        e.Graphics,
        "Durum",
        aktifMi ? "Devam Ediyor" : "Tamamlandı",
        left,
        ref y,
        fontBody,
        fontBodyBold);

    y += 18;
    int totalBoxHeight = 55;

    using (var totalBackBrush = new SolidBrush(Color.FromArgb(235, 240, 248)))
    using (var totalPen = new Pen(Color.FromArgb(31, 78, 121), 1))
    {
        var totalRect = new Rectangle(
            left,
            y,
            Math.Min(width, 380),
            totalBoxHeight);

        e.Graphics.FillRectangle(totalBackBrush, totalRect);
        e.Graphics.DrawRectangle(totalPen, totalRect);

        e.Graphics.DrawString(
            "TOPLAM TUTAR",
            fontBodyBold,
            blueBrush,
            totalRect.Left + 12,
            totalRect.Top + 9);

        e.Graphics.DrawString(
            toplamTutar.ToString("N2") + " TL",
            new Font("Arial", 13F, FontStyle.Bold),
            blackBrush,
            totalRect.Left + 12,
            totalRect.Top + 28);
    }

    y += totalBoxHeight + 35;

    using (var linePen = new Pen(Color.Gray, 1))
    {
        e.Graphics.DrawLine(linePen, left, y, right, y);
    }

    y += 22;

    e.Graphics.DrawString(
        "İMZALAR",
        fontSection,
        blueBrush,
        left,
        y);

    y += 40;

    int signatureWidth = (width / 2) - 30;

    int signature1X = left;
    int signature2X = left + width / 2;

    using (var signaturePen = new Pen(Color.Black, 1))
    {
        e.Graphics.DrawLine(
            signaturePen,
            signature1X,
            y,
            signature1X + signatureWidth,
            y);

        e.Graphics.DrawLine(
            signaturePen,
            signature2X,
            y,
            signature2X + signatureWidth,
            y);
    }

    e.Graphics.DrawString(
        "Müşteri",
        fontBodyBold,
        blackBrush,
        signature1X + (signatureWidth / 2) - 25,
        y + 8);

    e.Graphics.DrawString(
        "Yetkili",
        fontBodyBold,
        blackBrush,
        signature2X + (signatureWidth / 2) - 22,
        y + 8);

    y += 45;

    using (var linePen = new Pen(Color.LightGray, 1))
    {
        e.Graphics.DrawLine(linePen, left, y, right, y);
    }

    y += 18;

    e.Graphics.DrawString(
        "Yazdırma Tarihi: " + DateTime.Now.ToString("dd.MM.yyyy HH:mm"),
        fontSmall,
        blackBrush,
        left,
        y);

    string footer = "Rent A Car - Araç Kiralama Sistemi";

    SizeF footerSize = e.Graphics.MeasureString(footer, fontSmall);

    e.Graphics.DrawString(
        footer,
        fontSmall,
        Brushes.Gray,
        right - footerSize.Width,
        y);

    blueBrush.Dispose();

    e.HasMorePages = false;
}
    private void DrawPrintLine(
    Graphics graphics,
    string label,
    string value,
    int left,
    ref int y,
    Font font,
    Font boldFont)
{
    graphics.DrawString(
        label + ":",
        boldFont,
        Brushes.Black,
        left,
        y);

    graphics.DrawString(
        value,
        font,
        Brushes.Black,
        left + 115,
        y);

    y += 21;
}
}