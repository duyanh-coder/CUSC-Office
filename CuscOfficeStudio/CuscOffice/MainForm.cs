using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using CuscOffice.Controls;
using CuscOffice.Services;

namespace CuscOffice
{
    public class MainForm : Form
    {
        private Panel _headerPanel;
        private PictureBox _logoBox;
        private Label _brandLabel;
        private Button _btnLang;

        private MenuStrip _menuBar;
        private Panel _ribbonPanel;
        private ToolStrip _ribbonStrip;
        private Button _btnCollapseRibbon;
        private bool _ribbonCollapsed;

        private ComboBox _cmbFont;
        private ComboBox _cmbSize;

        private TabControl _docTabs;
        private StatusStrip _statusStrip;
        private ToolStripStatusLabel _lblStatus;
        private ToolStripStatusLabel _lblZoom;

        public MainForm(string initialFile = null)
        {
            Text = "CUSC OFFICE 2024";
            Width = 1366;
            Height = 860;
            MinimumSize = new Size(960, 640);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(243, 243, 243);

            BuildUI();
            AddWordTab();

            if (!string.IsNullOrEmpty(initialFile) && File.Exists(initialFile))
            {
                var doc = CurrentWord();
                if (doc != null)
                {
                    DocxHelper.LoadIntoRichTextBox(initialFile, doc.Editor);
                    doc.FilePath = initialFile;
                    doc.DocumentTitle = Path.GetFileName(initialFile);
                    _docTabs.SelectedTab.Text = doc.DocumentTitle;
                    UpdateStatus();
                }
            }
        }

        private void BuildUI()
        {
            // 1. Header Bar with CUSC Logo
            _headerPanel = new Panel { Dock = DockStyle.Top, Height = 40, BackColor = Color.FromArgb(24, 90, 189) };
            _logoBox = new PictureBox { Location = new Point(10, 7), Size = new Size(46, 26), SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White };
            string logoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "cusc-logo.png");
            if (File.Exists(logoPath)) _logoBox.Image = Image.FromFile(logoPath);

            _brandLabel = new Label
            {
                Text = "CUSC OFFICE",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 10.5F, FontStyle.Bold),
                Location = new Point(64, 10),
                AutoSize = true
            };

            _btnLang = new Button
            {
                Text = "🌐 EN",
                ForeColor = Color.White,
                BackColor = Color.FromArgb(40, 108, 206),
                FlatStyle = FlatStyle.Flat,
                Size = new Size(68, 26),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                Location = new Point(Width - 96, 7)
            };
            _btnLang.FlatAppearance.BorderSize = 0;
            _btnLang.Click += (s, e) =>
            {
                I18n.Lang = I18n.Lang == "en" ? "vi" : "en";
                _btnLang.Text = I18n.Lang == "en" ? "🌐 EN" : "🌐 VI";
                RebuildMenusAndRibbon("home");
            };

            _headerPanel.Controls.AddRange(new Control[] { _logoBox, _brandLabel, _btnLang });

            // 2. Menu Bar (File Dropdown + Ribbon Tabs)
            _menuBar = new MenuStrip { Dock = DockStyle.Top, BackColor = Color.FromArgb(243, 243, 243), Font = new Font("Segoe UI", 9.5F) };

            // 3. Ribbon Body + Bottom-Right Collapse Toggle
            _ribbonPanel = new Panel { Dock = DockStyle.Top, Height = 52, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };
            _ribbonStrip = new ToolStrip
            {
                Dock = DockStyle.Fill,
                GripStyle = ToolStripGripStyle.Hidden,
                BackColor = Color.White,
                RenderMode = ToolStripRenderMode.System,
                AutoSize = false,
                Height = 50
            };
            _btnCollapseRibbon = new Button
            {
                Text = "▲",
                Size = new Size(24, 22),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.5F),
                Dock = DockStyle.Right
            };
            _btnCollapseRibbon.FlatAppearance.BorderSize = 0;
            _btnCollapseRibbon.Click += (s, e) => ToggleRibbonCollapse();

            _ribbonPanel.Controls.Add(_ribbonStrip);
            _ribbonPanel.Controls.Add(_btnCollapseRibbon);

            // 4. Multi-Document TabControl (🏠 Hub + Docs)
            _docTabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9.5F) };
            _docTabs.SelectedIndexChanged += (s, e) => UpdateStatus();
            BuildHubTab();

            // 5. Status Bar with - 100% + Zoom
            _statusStrip = new StatusStrip { BackColor = Color.FromArgb(240, 240, 240) };
            _lblStatus = new ToolStripStatusLabel("Ready") { Spring = true, TextAlign = ContentAlignment.MiddleLeft };
            var btnZoomOut = new ToolStripButton(" − ") { ToolTipText = "Zoom Out" };
            _lblZoom = new ToolStripStatusLabel("100%");
            var btnZoomIn = new ToolStripButton(" + ") { ToolTipText = "Zoom In" };
            btnZoomOut.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetZoom(d.ZoomPercent - 10); };
            btnZoomIn.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetZoom(d.ZoomPercent + 10); };
            _statusStrip.Items.AddRange(new ToolStripItem[] { _lblStatus, btnZoomOut, _lblZoom, btnZoomIn });

            Controls.Add(_docTabs);
            Controls.Add(_ribbonPanel);
            Controls.Add(_menuBar);
            Controls.Add(_headerPanel);
            Controls.Add(_statusStrip);

            RebuildMenusAndRibbon("home");
        }

        private void BuildHubTab()
        {
            var hubPage = new TabPage("🏠") { BackColor = Color.FromArgb(245, 245, 245), Padding = new Padding(28) };
            var lblTitle = new Label { Text = I18n.T("hub_title"), Font = new Font("Segoe UI", 18F, FontStyle.Bold), AutoSize = true, Location = new Point(28, 24) };
            var lblSub = new Label { Text = I18n.T("hub_sub"), Font = new Font("Segoe UI", 10.5F), ForeColor = Color.DimGray, AutoSize = true, Location = new Point(30, 62) };

            var btnNewWord = MakeAppCard("CUSC-Word", "Soạn thảo văn bản (.docx, .rtf, PDF)", Color.FromArgb(24, 90, 189), new Point(30, 110));
            btnNewWord.Click += (s, e) => AddWordTab();

            var btnNewExcel = MakeAppCard("CUSC-Excel (Phase 2)", "Bảng tính DataGridView thuần Windows", Color.FromArgb(16, 124, 65), new Point(270, 110));
            btnNewExcel.Click += (s, e) => AddExcelTab();

            var btnNewPpt = MakeAppCard("CUSC-PowerPoint (Phase 3)", "Trình chiếu GDI+ thuần Windows", Color.FromArgb(196, 62, 28), new Point(510, 110));
            btnNewPpt.Click += (s, e) => AddPowerPointTab();

            hubPage.Controls.AddRange(new Control[] { lblTitle, lblSub, btnNewWord, btnNewExcel, btnNewPpt });
            _docTabs.TabPages.Add(hubPage);
        }

        private Button MakeAppCard(string title, string desc, Color accent, Point loc)
        {
            var b = new Button
            {
                Location = loc,
                Size = new Size(220, 105),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(12),
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                ForeColor = accent,
                Text = title + "\r\n\r\n" + desc
            };
            b.FlatAppearance.BorderColor = Color.LightGray;
            return b;
        }

        private void AddWordTab()
        {
            var doc = new WordDocumentControl();
            doc.DocumentTitle = string.Format("Document{0}.docx", _docTabs.TabPages.Count);
            var page = new TabPage(doc.DocumentTitle);
            doc.StatusUpdated += () => UpdateStatus();
            doc.SelectionChangedNotify += () => SyncSelectionToRibbon();
            page.Controls.Add(doc);
            _docTabs.TabPages.Add(page);
            _docTabs.SelectedTab = page;
            UpdateStatus();
        }

        private void AddExcelTab()
        {
            var page = new TabPage(string.Format("Book{0}.xlsx", _docTabs.TabPages.Count));
            var grid = new DataGridView { Dock = DockStyle.Fill, ColumnCount = 10, RowCount = 25, BackgroundColor = Color.White };
            for (int c = 0; c < 10; c++) grid.Columns[c].Name = ((char)('A' + c)).ToString();
            page.Controls.Add(grid);
            _docTabs.TabPages.Add(page);
            _docTabs.SelectedTab = page;
        }

        private void AddPowerPointTab()
        {
            var page = new TabPage(string.Format("Presentation{0}.pptx", _docTabs.TabPages.Count)) { BackColor = Color.FromArgb(40, 40, 46) };
            var slide = new Panel { Size = new Size(800, 450), BackColor = Color.White, Location = new Point(120, 60) };
            var txt = new TextBox { Multiline = true, Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, Font = new Font("Segoe UI", 20F), Text = "CUSC PowerPoint Slide 1", TextAlign = HorizontalAlignment.Center };
            slide.Controls.Add(txt);
            page.Controls.Add(slide);
            _docTabs.TabPages.Add(page);
            _docTabs.SelectedTab = page;
        }

        private WordDocumentControl CurrentWord()
        {
            if (_docTabs.SelectedTab == null || _docTabs.SelectedTab.Controls.Count == 0) return null;
            return _docTabs.SelectedTab.Controls[0] as WordDocumentControl;
        }

        private void ToggleRibbonCollapse()
        {
            _ribbonCollapsed = !_ribbonCollapsed;
            _ribbonPanel.Height = _ribbonCollapsed ? 24 : 52;
            _ribbonStrip.Visible = !_ribbonCollapsed;
            _btnCollapseRibbon.Text = _ribbonCollapsed ? "▼" : "▲";
        }

        private void RebuildMenusAndRibbon(string activeTab)
        {
            _menuBar.Items.Clear();

            // File Dropdown Menu (MS Word style)
            var mFile = new ToolStripMenuItem(I18n.T("file")) { ForeColor = Color.FromArgb(24, 90, 189), Font = new Font("Segoe UI", 9.5F, FontStyle.Bold) };
            mFile.DropDownItems.Add(I18n.T("new"), null, (s, e) => AddWordTab());
            mFile.DropDownItems.Add(I18n.T("open"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.OpenDocument(); });
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add(I18n.T("save"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.SaveDocument(false); });
            mFile.DropDownItems.Add(I18n.T("saveas"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.SaveDocument(true); });
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add(I18n.T("exportpdf"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.ExportToPdfNative(); });
            mFile.DropDownItems.Add(I18n.T("preview"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.PrintPreview(); });
            mFile.DropDownItems.Add(I18n.T("print"), null, (s, e) => { var d = CurrentWord(); if (d != null) d.PrintWithDialog(); });
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add(I18n.T("exit"), null, (s, e) => Close());
            _menuBar.Items.Add(mFile);

            string[] tabs = { "home", "edit", "view", "insert", "format", "table", "tools", "window", "help" };
            foreach (string id in tabs)
            {
                var item = new ToolStripMenuItem(I18n.T(id));
                string captured = id;
                item.Click += (s, e) =>
                {
                    if (_ribbonCollapsed) ToggleRibbonCollapse();
                    PopulateRibbon(captured);
                };
                _menuBar.Items.Add(item);
            }

            PopulateRibbon(activeTab);
        }

        private void PopulateRibbon(string tabId)
        {
            _ribbonStrip.Items.Clear();

            if (tabId == "home" || tabId == "format")
            {
                var btnPaste = new ToolStripButton(I18n.T("paste")) { ToolTipText = "Ctrl+V" };
                btnPaste.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.Paste(); };
                var btnCut = new ToolStripButton(I18n.T("cut")) { ToolTipText = "Ctrl+X" };
                btnCut.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.Cut(); };
                var btnCopy = new ToolStripButton(I18n.T("copy")) { ToolTipText = "Ctrl+C" };
                btnCopy.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.Copy(); };

                _cmbFont = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 125 };
                _cmbFont.Items.AddRange(new object[] { "", "Calibri", "Segoe UI", "Times New Roman", "Arial", "Georgia", "Consolas" });
                _cmbFont.SelectedIndexChanged += (s, e) =>
                {
                    string f = Convert.ToString(_cmbFont.SelectedItem);
                    var d = CurrentWord();
                    if (!string.IsNullOrEmpty(f) && d != null) d.ApplyFontFamily(f);
                };

                _cmbSize = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 52 };
                _cmbSize.Items.AddRange(new object[] { "", "8", "10", "11", "12", "14", "16", "18", "24", "36" });
                _cmbSize.SelectedIndexChanged += (s, e) =>
                {
                    float sz;
                    var d = CurrentWord();
                    if (float.TryParse(Convert.ToString(_cmbSize.SelectedItem), out sz) && d != null) d.ApplyFontSize(sz);
                };

                var btnB = new ToolStripButton("B") { Font = new Font("Segoe UI", 9.5F, FontStyle.Bold) };
                btnB.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFontStyle(FontStyle.Bold); };
                var btnI = new ToolStripButton("I") { Font = new Font("Segoe UI", 9.5F, FontStyle.Italic) };
                btnI.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFontStyle(FontStyle.Italic); };
                var btnU = new ToolStripButton("U") { Font = new Font("Segoe UI", 9.5F, FontStyle.Underline) };
                btnU.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFontStyle(FontStyle.Underline); };
                var btnS = new ToolStripButton("S") { Font = new Font("Segoe UI", 9.5F, FontStyle.Strikeout) };
                btnS.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFontStyle(FontStyle.Strikeout); };

                var btnFontColor = new ToolStripButton("A ▾") { ToolTipText = "Font Color" };
                btnFontColor.Click += (s, e) =>
                {
                    var d = CurrentWord();
                    if (d == null) return;
                    var pop = new OfficeColorPopup("Font Color", Color.Black, c => { d.Editor.SelectionColor = c; d.Editor.Focus(); });
                    pop.Location = Cursor.Position;
                    pop.Show(this);
                };

                var btnBgColor = new ToolStripButton("ab ▾") { ToolTipText = "Background Color" };
                btnBgColor.Click += (s, e) =>
                {
                    var d = CurrentWord();
                    if (d == null) return;
                    var pop = new OfficeColorPopup("Background Color", Color.White, c => { d.Editor.SelectionBackColor = c; d.Editor.Focus(); });
                    pop.Location = Cursor.Position;
                    pop.Show(this);
                };

                var btnLeft = new ToolStripButton("⫷") { ToolTipText = "Align Left" };
                btnLeft.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectionAlignment = HorizontalAlignment.Left; };
                var btnCenter = new ToolStripButton("⫶") { ToolTipText = "Center" };
                btnCenter.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectionAlignment = HorizontalAlignment.Center; };
                var btnRight = new ToolStripButton("⫸") { ToolTipText = "Align Right" };
                btnRight.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectionAlignment = HorizontalAlignment.Right; };
                var btnBullet = new ToolStripButton("• List");
                btnBullet.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectionBullet = !d.Editor.SelectionBullet; };

                var btnFind = new ToolStripButton(I18n.T("find"));
                btnFind.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFindBar(); };

                _ribbonStrip.Items.AddRange(new ToolStripItem[]
                {
                    btnPaste, btnCut, btnCopy, new ToolStripSeparator(),
                    new ToolStripControlHost(_cmbFont), new ToolStripControlHost(_cmbSize),
                    btnB, btnI, btnU, btnS, btnFontColor, btnBgColor, new ToolStripSeparator(),
                    btnLeft, btnCenter, btnRight, btnBullet, new ToolStripSeparator(), btnFind
                });
                SyncSelectionToRibbon();
            }
            else if (tabId == "edit")
            {
                var bUndo = new ToolStripButton(I18n.T("undo")); bUndo.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.Undo(); };
                var bRedo = new ToolStripButton(I18n.T("redo")); bRedo.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.Redo(); };
                var bFind = new ToolStripButton(I18n.T("find")); bFind.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleFindBar(); };
                var bSel = new ToolStripButton("Select All"); bSel.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectAll(); };
                _ribbonStrip.Items.AddRange(new ToolStripItem[] { bUndo, bRedo, new ToolStripSeparator(), bFind, bSel });
            }
            else if (tabId == "view")
            {
                var bRuler = new ToolStripButton(I18n.T("ruler")); bRuler.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.ToggleRuler(); };
                var bZ100 = new ToolStripButton("100%"); bZ100.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetZoom(100); };
                var bZ125 = new ToolStripButton("125%"); bZ125.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetZoom(125); };
                var bPrev = new ToolStripButton(I18n.T("preview")); bPrev.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.PrintPreview(); };
                _ribbonStrip.Items.AddRange(new ToolStripItem[] { bRuler, new ToolStripSeparator(), bZ100, bZ125, new ToolStripSeparator(), bPrev });
            }
            else if (tabId == "insert" || tabId == "table")
            {
                var bImg = new ToolStripButton(I18n.T("pic")); bImg.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.InsertImageFromFile(); };
                var bTbl3 = new ToolStripButton("Table 3×3"); bTbl3.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.InsertTable(3, 3); };
                var bTbl5 = new ToolStripButton("Table 5×4"); bTbl5.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.InsertTable(5, 4); };
                var bDate = new ToolStripButton("Date & Time"); bDate.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.Editor.SelectedText = DateTime.Now.ToString("dd/MM/yyyy HH:mm"); };
                _ribbonStrip.Items.AddRange(new ToolStripItem[] { bImg, bTbl3, bTbl5, bDate });
            }
            else if (tabId == "tools")
            {
                var bWc = new ToolStripButton(I18n.T("wordcount")); bWc.Click += (s, e) => { var d = CurrentWord(); MessageBox.Show(d != null ? d.GetStatusSummary() : "", "Word Count"); };
                var bPort = new ToolStripButton(I18n.T("portrait")); bPort.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetOrientation(false); };
                var bLand = new ToolStripButton(I18n.T("landscape")); bLand.Click += (s, e) => { var d = CurrentWord(); if (d != null) d.SetOrientation(true); };
                var cmbPaper = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
                cmbPaper.Items.AddRange(new object[] { "A4", "A3", "A5", "B4", "B5", "Letter", "Legal" });
                var cur = CurrentWord();
                cmbPaper.SelectedItem = cur != null ? cur.PaperSizeName : "A4";
                cmbPaper.SelectedIndexChanged += (s, e) => { var d = CurrentWord(); if (d != null) d.SetPaperSize(Convert.ToString(cmbPaper.SelectedItem)); };
                _ribbonStrip.Items.AddRange(new ToolStripItem[] { bWc, new ToolStripSeparator(), bPort, bLand, new ToolStripControlHost(cmbPaper) });
            }
            else if (tabId == "window")
            {
                var bW = new ToolStripButton("+ Word"); bW.Click += (s, e) => AddWordTab();
                var bE = new ToolStripButton("+ Excel"); bE.Click += (s, e) => AddExcelTab();
                var bP = new ToolStripButton("+ PowerPoint"); bP.Click += (s, e) => AddPowerPointTab();
                _ribbonStrip.Items.AddRange(new ToolStripItem[] { bW, bE, bP });
            }
            else
            {
                var bAbout = new ToolStripButton("About CUSC OFFICE");
                bAbout.Click += (s, e) => MessageBox.Show("CUSC OFFICE 2024\r\nNative Visual Studio WinForms Desktop Software (.NET Framework 4.7.2)", "About");
                _ribbonStrip.Items.Add(bAbout);
            }
        }

        private void SyncSelectionToRibbon()
        {
            var d = CurrentWord();
            if (d == null || _cmbFont == null || _cmbSize == null) return;
            string fn = d.GetSelectionFontName();
            string fs = d.GetSelectionFontSize();
            _cmbFont.SelectedItem = _cmbFont.Items.Contains(fn) ? fn : "";
            _cmbSize.SelectedItem = _cmbSize.Items.Contains(fs) ? fs : "";
        }

        private void UpdateStatus()
        {
            var d = CurrentWord();
            if (d != null)
            {
                _lblStatus.Text = d.GetStatusSummary();
                _lblZoom.Text = d.ZoomPercent + "%";
                if (_docTabs.SelectedTab != null) _docTabs.SelectedTab.Text = d.DocumentTitle;
            }
            else
            {
                _lblStatus.Text = "CUSC OFFICE 2024 — Native Windows Software";
                _lblZoom.Text = "100%";
            }
        }
    }
}
