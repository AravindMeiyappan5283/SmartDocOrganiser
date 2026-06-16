using System;
using System.Drawing;
using System.Windows.Forms;

namespace SmartDocOrganizer
{
    partial class MainForm
    {
        private System.ComponentModel.IContainer components = null;

        private GroupBox    grpConfig, grpLog, grpCompare;
        private Label       lblServer, lblDatabase, lblAuth, lblOutput, lblFlags, lblStatus;
        private Button      btnTest, btnOpenConfig, btnStart, btnCancel, btnCompare;
        private RichTextBox txtLog;
        private ProgressBar progressBar;
        private DataGridView dgvCompare;
        private Label       lblCompareStatus;

        protected override void Dispose(bool disposing)
        {
            if (disposing && components != null) components.Dispose();
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();

            // Form
            this.Text            = "SmartDoc File Organizer";
            this.Size            = new Size(1000, 760);
            this.MinimumSize     = new Size(1000, 760);
            this.StartPosition   = FormStartPosition.CenterScreen;
            this.Font            = new Font("Segoe UI", 9f);
            this.BackColor       = Color.FromArgb(245, 247, 250);
            this.FormBorderStyle = FormBorderStyle.Sizable;

            // Banner
            var pnlBanner = new Panel { Dock = DockStyle.Top, Height = 54, BackColor = Color.FromArgb(30, 60, 114) };
            var lblTitle  = new Label
            {
                Text = "  \U0001F4C2  SmartDoc File Organizer",
                ForeColor = Color.White, Font = new Font("Segoe UI", 13f, FontStyle.Bold),
                Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft
            };
            var lblSub = new Label
            {
                Text = "   Organise attachments  ›  Financial Year  ›  DocType  ›  Month",
                ForeColor = Color.FromArgb(170, 195, 235), Font = new Font("Segoe UI", 8f),
                Dock = DockStyle.Bottom, Height = 17, TextAlign = ContentAlignment.MiddleLeft
            };
            pnlBanner.Controls.Add(lblTitle);
            pnlBanner.Controls.Add(lblSub);

            // Config summary group
            grpConfig = new GroupBox
            {
                Text      = "Active Configuration  (edit appsettings.json to change)",
                Location  = new Point(10, 64), Size = new Size(970, 128),
                Font      = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 60, 114)
            };
            int ly = 22;
            lblServer   = MakeLbl("", 12, ly); ly += 19;
            lblDatabase = MakeLbl("", 12, ly); ly += 19;
            lblAuth     = MakeLbl("", 12, ly); ly += 19;
            lblOutput   = MakeLbl("", 12, ly); ly += 19;
            lblFlags    = MakeLbl("", 12, ly);

            btnOpenConfig = MakeBtn("\u270E  Edit appsettings.json", 720, 20, 230, 28,
                Color.FromArgb(30, 60, 114));
            btnOpenConfig.Click += btnOpenConfig_Click;

            btnTest = MakeBtn("\u2714  Test Connection", 720, 56, 230, 28,
                Color.FromArgb(0, 100, 0));
            btnTest.Click += btnTest_Click;

            grpConfig.Controls.AddRange(new Control[]
                { lblServer, lblDatabase, lblAuth, lblOutput, lblFlags, btnOpenConfig, btnTest });

            // Action buttons row
            btnStart = MakeBtn("\u25BA  Start Organising", 530, 202, 190, 34,
                Color.FromArgb(34, 139, 34), 10f);
            btnStart.Click += btnStart_Click;

            btnCompare = MakeBtn("\U0001F50D  Compare Folders", 730, 202, 190, 34,
                Color.FromArgb(30, 60, 114), 10f);
            btnCompare.Click += btnCompare_Click;

            btnCancel = MakeBtn("\u2716  Cancel", 930, 202, 50, 34,
                Color.FromArgb(180, 40, 40));
            btnCancel.Enabled = false;
            btnCancel.Click  += btnCancel_Click;

            // Progress
            progressBar = new ProgressBar
            {
                Location = new Point(10, 245), Width = 970, Height = 20,
                Style    = ProgressBarStyle.Continuous
            };
            lblStatus = new Label
            {
                Location  = new Point(10, 268), Width = 970, Height = 18,
                ForeColor = Color.FromArgb(80, 80, 80), Text = "Ready."
            };

            // Activity Log
            grpLog = new GroupBox
            {
                Text      = "Activity Log",
                Location  = new Point(10, 288), Size = new Size(970, 170),
                Font      = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 60, 114)
            };
            txtLog = new RichTextBox
            {
                Location   = new Point(6, 18), Size = new Size(956, 142),
                ReadOnly   = true, BackColor = Color.FromArgb(18, 18, 28),
                ForeColor  = Color.LightGreen, Font = new Font("Consolas", 8.5f),
                ScrollBars = RichTextBoxScrollBars.Vertical, BorderStyle = BorderStyle.None
            };
            grpLog.Controls.Add(txtLog);

            // Compare Results group
            grpCompare = new GroupBox
            {
                Text      = "Compare Results  —  Files in Source (DB) missing from Target folder",
                Location  = new Point(10, 466), Size = new Size(970, 256),
                Font      = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 60, 114)
            };

            lblCompareStatus = new Label
            {
                Location  = new Point(8, 18), Width = 700, Height = 18,
                ForeColor = Color.FromArgb(80, 80, 80),
                Text      = "Click 'Compare Folders' to scan for missing files."
            };

            var btnExportCompare = MakeBtn("\U0001F4E5  Export to Excel", 800, 14, 160, 26,
                Color.FromArgb(30, 60, 114));
            btnExportCompare.Click += btnExportCompare_Click;

            dgvCompare = new DataGridView
            {
                Location           = new Point(6, 40),
                Size               = new Size(956, 208),
                ReadOnly           = true,
                AllowUserToAddRows = false,
                RowHeadersVisible  = false,
                BackgroundColor    = Color.White,
                BorderStyle        = BorderStyle.None,
                GridColor          = Color.FromArgb(220, 220, 220),
                Font               = new Font("Segoe UI", 8.5f),
                AutoSizeColumnsMode= DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode      = DataGridViewSelectionMode.FullRowSelect,
                ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = Color.FromArgb(30, 60, 114),
                    ForeColor = Color.White,
                    Font      = new Font("Segoe UI", 9f, FontStyle.Bold),
                    Alignment = DataGridViewContentAlignment.MiddleLeft
                },
                EnableHeadersVisualStyles = false
            };
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colStatus",   HeaderText = "Status",      FillWeight = 18 });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colAttachID", HeaderText = "Attach ID",   FillWeight = 8  });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDocKey",   HeaderText = "Doc Key",     FillWeight = 8  });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDocDate",  HeaderText = "Doc Date",    FillWeight = 10 });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDocType",  HeaderText = "Doc Type",    FillWeight = 16 });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colFileName", HeaderText = "File Name",   FillWeight = 20 });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDocPath",  HeaderText = "DB Path",     FillWeight = 40 });
            dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { Name = "colExpected", HeaderText = "Expected Path", FillWeight = 40 });
            dgvCompare.CellFormatting += dgvCompare_CellFormatting;

            grpCompare.Controls.AddRange(new Control[] { lblCompareStatus, btnExportCompare, dgvCompare });

            this.Controls.AddRange(new Control[]
            {
                pnlBanner, grpConfig,
                btnStart, btnCompare, btnCancel,
                progressBar, lblStatus,
                grpLog, grpCompare
            });

            this.ResumeLayout(false);
        }

        // ── Row colouring for compare grid ────────────────────────────────────
        private void dgvCompare_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var row = dgvCompare.Rows[e.RowIndex];
            string status = row.Cells["colStatus"].Value?.ToString() ?? "";
            Color bg = status switch
            {
                "Missing in Target"       => Color.FromArgb(255, 199, 206),   // red
                "In Target — Not in DB"   => Color.FromArgb(255, 242, 204),   // yellow
                "Matched"                 => Color.FromArgb(198, 239, 206),   // green
                _                         => Color.White
            };
            e.CellStyle.BackColor = bg;
            e.CellStyle.ForeColor = Color.FromArgb(40, 40, 40);
        }

        // ── Factory helpers ───────────────────────────────────────────────────
        private static Label MakeLbl(string text, int x, int y) =>
            new Label
            {
                Text      = text, Location = new Point(x, y), Size = new Size(700, 18),
                Font      = new Font("Segoe UI", 8.5f), ForeColor = Color.FromArgb(50, 50, 50)
            };

        private static Button MakeBtn(string text, int x, int y, int w, int h,
            Color back, float fontSize = 9f)
        {
            var b = new Button
            {
                Text      = text, Location = new Point(x, y), Size = new Size(w, h),
                BackColor = back, ForeColor = Color.White,
                Font      = new Font("Segoe UI", fontSize, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }
    }
}
