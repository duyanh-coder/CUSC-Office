using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using CuscOffice.Services;

namespace CuscOffice.Controls
{
    public class WordDocumentControl : UserControl
    {
        public RichTextBox Editor { get; private set; }
        public string FilePath { get; set; }
        public string DocumentTitle { get; set; }
        public string PaperSizeName { get; private set; }
        public bool IsLandscape { get; private set; }
        public int ZoomPercent { get; private set; }
        public bool ShowRuler { get; set; }

        private readonly Panel _scrollHost;
        private readonly Panel _rulerPanel;
        private readonly Panel _paperPanel;
        private readonly Panel _findBar;
        private readonly TextBox _txtFind;
        private readonly TextBox _txtReplace;
        private readonly PrintDocument _printDoc;
        private int _printCharIndex;

        public event Action StatusUpdated;
        public event Action SelectionChangedNotify;

        private static readonly Dictionary<string, Size> PaperSizesPx = new Dictionary<string, Size>
        {
            { "A3", new Size(1123, 1587) },
            { "A4", new Size(794, 1123) },
            { "A5", new Size(559, 794) },
            { "B4", new Size(945, 1334) },
            { "B5", new Size(665, 945) },
            { "Letter", new Size(816, 1056) },
            { "Legal", new Size(816, 1344) }
        };

        public WordDocumentControl()
        {
            DocumentTitle = "Document1.docx";
            PaperSizeName = "A4";
            ZoomPercent = 100;
            ShowRuler = true;
            Dock = DockStyle.Fill;
            BackColor = Color.FromArgb(232, 232, 232);

            _rulerPanel = new Panel { Dock = DockStyle.Top, Height = 24, BackColor = Color.FromArgb(245, 245, 245) };
            _rulerPanel.Paint += RulerPanel_Paint;

            _findBar = new Panel { Dock = DockStyle.Top, Height = 34, BackColor = Color.White, Visible = false, Padding = new Padding(8, 4, 8, 4) };
            _txtFind = new TextBox { Width = 170, Location = new Point(10, 6) };
            _txtReplace = new TextBox { Width = 170, Location = new Point(188, 6) };
            var btnReplaceAll = new Button { Text = "Replace All", Location = new Point(366, 5), Size = new Size(88, 24), BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnReplaceAll.Click += (s, e) => ReplaceAll();
            var btnCloseFind = new Button { Text = "×", Location = new Point(460, 5), Size = new Size(28, 24), FlatStyle = FlatStyle.Flat };
            btnCloseFind.Click += (s, e) => _findBar.Visible = false;
            _findBar.Controls.AddRange(new Control[] { _txtFind, _txtReplace, btnReplaceAll, btnCloseFind });

            _scrollHost = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.FromArgb(230, 230, 230) };
            _paperPanel = new Panel { BackColor = Color.White, Padding = new Padding(64, 56, 64, 56) };
            _paperPanel.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(200, 200, 200)))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, _paperPanel.Width - 1, _paperPanel.Height - 1);
                }
            };

            Editor = new RichTextBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = new Font("Calibri", 12F),
                AcceptsTab = true,
                HideSelection = false,
                DetectUrls = true
            };
            Editor.TextChanged += (s, e) => { if (StatusUpdated != null) StatusUpdated(); };
            Editor.SelectionChanged += (s, e) => { if (SelectionChangedNotify != null) SelectionChangedNotify(); };

            _paperPanel.Controls.Add(Editor);
            _scrollHost.Controls.Add(_paperPanel);
            _scrollHost.Resize += (s, e) => CenterPaper();

            Controls.Add(_scrollHost);
            Controls.Add(_findBar);
            Controls.Add(_rulerPanel);

            _printDoc = new PrintDocument();
            _printDoc.BeginPrint += (s, e) => _printCharIndex = 0;
            _printDoc.PrintPage += PrintDoc_PrintPage;

            Editor.Text =
                "CUSC OFFICE 2024 — Native Windows Software\r\n\r\n" +
                "Đây là phần mềm WinForms thuần (Visual Studio .NET) — không sử dụng WebView hay trình duyệt web.\r\n" +
                "Hỗ trợ mở/lưu trực tiếp .docx, .rtf, .txt, in ấn nhiều trang qua PrintDocument và xuất Microsoft Print to PDF.";

            Editor.Select(0, 41);
            Editor.SelectionFont = new Font("Calibri", 18F, FontStyle.Bold);
            Editor.SelectionColor = Color.FromArgb(24, 90, 189);
            Editor.Select(Editor.TextLength, 0);

            ApplyPaperLayout();
        }

        private void RulerPanel_Paint(object sender, PaintEventArgs e)
        {
            int left = _paperPanel.Left + _paperPanel.Padding.Left;
            int right = _paperPanel.Right - _paperPanel.Padding.Right;
            e.Graphics.FillRectangle(Brushes.White, left, 3, Math.Max(10, right - left), 18);
            using (var font = new Font("Segoe UI", 7F))
            {
                int cm = 0;
                for (int x = left; x <= right; x += 38)
                {
                    e.Graphics.DrawLine(Pens.Gray, x, 14, x, 21);
                    e.Graphics.DrawString(cm.ToString(), font, Brushes.DimGray, x + 2, 4);
                    cm++;
                }
            }
        }

        private void CenterPaper()
        {
            int x = Math.Max(20, (_scrollHost.ClientSize.Width - _paperPanel.Width) / 2);
            _paperPanel.Location = new Point(x, 20);
            _rulerPanel.Invalidate();
        }

        public void ApplyPaperLayout()
        {
            Size baseSize = PaperSizesPx.ContainsKey(PaperSizeName) ? PaperSizesPx[PaperSizeName] : PaperSizesPx["A4"];
            int w = IsLandscape ? baseSize.Height : baseSize.Width;
            int h = IsLandscape ? baseSize.Width : baseSize.Height;
            _paperPanel.Size = new Size(w, h);
            CenterPaper();
            if (StatusUpdated != null) StatusUpdated();
        }

        public void SetPaperSize(string name)
        {
            if (PaperSizesPx.ContainsKey(name))
            {
                PaperSizeName = name;
                ApplyPaperLayout();
            }
        }

        public void SetOrientation(bool landscape)
        {
            IsLandscape = landscape;
            _printDoc.DefaultPageSettings.Landscape = landscape;
            ApplyPaperLayout();
        }

        public void SetMargins(int leftRight, int topBottom)
        {
            _paperPanel.Padding = new Padding(leftRight, topBottom, leftRight, topBottom);
            _rulerPanel.Invalidate();
        }

        public void SetZoom(int percent)
        {
            ZoomPercent = Math.Max(50, Math.Min(200, percent));
            Editor.ZoomFactor = ZoomPercent / 100f;
            if (StatusUpdated != null) StatusUpdated();
        }

        public void ToggleRuler()
        {
            ShowRuler = !ShowRuler;
            _rulerPanel.Visible = ShowRuler;
        }

        public void ToggleFindBar()
        {
            _findBar.Visible = !_findBar.Visible;
            if (_findBar.Visible) _txtFind.Focus();
        }

        private void ReplaceAll()
        {
            string find = _txtFind.Text;
            if (string.IsNullOrEmpty(find)) return;
            Editor.Text = Editor.Text.Replace(find, _txtReplace.Text);
        }

        public string GetSelectionFontName()
        {
            return Editor.SelectionFont != null ? Editor.SelectionFont.FontFamily.Name : "";
        }

        public string GetSelectionFontSize()
        {
            return Editor.SelectionFont != null ? Math.Round(Editor.SelectionFont.Size).ToString() : "";
        }

        public void ApplyFontFamily(string family)
        {
            if (string.IsNullOrEmpty(family)) return;
            Font cur = Editor.SelectionFont ?? Editor.Font;
            Editor.SelectionFont = new Font(family, cur.Size, cur.Style);
            Editor.Focus();
        }

        public void ApplyFontSize(float size)
        {
            Font cur = Editor.SelectionFont ?? Editor.Font;
            Editor.SelectionFont = new Font(cur.FontFamily, size, cur.Style);
            Editor.Focus();
        }

        public void ToggleFontStyle(FontStyle style)
        {
            Font cur = Editor.SelectionFont ?? Editor.Font;
            FontStyle next = (cur.Style & style) == style ? (cur.Style & ~style) : (cur.Style | style);
            Editor.SelectionFont = new Font(cur.FontFamily, cur.Size, next);
            Editor.Focus();
        }

        public void InsertTable(int rows, int cols)
        {
            var sb = new StringBuilder(@"{\rtf1\ansi ");
            int cellW = 2400;
            for (int r = 0; r < rows; r++)
            {
                sb.Append(@"\trowd\trgaph108");
                for (int c = 1; c <= cols; c++)
                {
                    sb.Append(@"\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx").Append(c * cellW);
                }
                for (int c = 0; c < cols; c++)
                {
                    sb.Append(@" Cell ").Append(r + 1).Append(".").Append(c + 1).Append(@"\cell");
                }
                sb.Append(@"\row");
            }
            sb.Append("}");
            Editor.SelectedRtf = sb.ToString();
        }

        public void InsertImageFromFile()
        {
            using (var dlg = new OpenFileDialog { Filter = "Images (*.png;*.jpg;*.bmp)|*.png;*.jpg;*.bmp" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    using (var img = Image.FromFile(dlg.FileName))
                    {
                        Clipboard.SetImage(img);
                        Editor.Paste();
                    }
                }
            }
        }

        public void OpenDocument()
        {
            using (var dlg = new OpenFileDialog { Filter = "Word Documents (*.docx;*.rtf;*.txt)|*.docx;*.rtf;*.txt" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    DocxHelper.LoadIntoRichTextBox(dlg.FileName, Editor);
                    FilePath = dlg.FileName;
                    DocumentTitle = Path.GetFileName(dlg.FileName);
                    if (StatusUpdated != null) StatusUpdated();
                }
            }
        }

        public void SaveDocument(bool saveAs)
        {
            if (saveAs || string.IsNullOrEmpty(FilePath))
            {
                using (var dlg = new SaveFileDialog { FileName = DocumentTitle, Filter = "Word Document (*.docx)|*.docx|Rich Text (*.rtf)|*.rtf|Text (*.txt)|*.txt" })
                {
                    if (dlg.ShowDialog() != DialogResult.OK) return;
                    FilePath = dlg.FileName;
                    DocumentTitle = Path.GetFileName(dlg.FileName);
                }
            }
            DocxHelper.SaveFromRichTextBox(FilePath, Editor);
            if (StatusUpdated != null) StatusUpdated();
        }

        public void PrintPreview()
        {
            using (var preview = new PrintPreviewDialog { Document = _printDoc, Width = 1000, Height = 720 })
            {
                preview.ShowDialog(this);
            }
        }

        public void PrintWithDialog()
        {
            using (var dlg = new PrintDialog { Document = _printDoc, AllowSomePages = true, AllowSelection = true })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    _printDoc.Print();
                }
            }
        }

        public void ExportToPdfNative()
        {
            foreach (string printer in PrinterSettings.InstalledPrinters)
            {
                if (printer.IndexOf("Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    _printDoc.PrinterSettings.PrinterName = printer;
                    using (var dlg = new SaveFileDialog { FileName = Path.ChangeExtension(DocumentTitle, ".pdf"), Filter = "PDF Document (*.pdf)|*.pdf" })
                    {
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            _printDoc.PrinterSettings.PrintToFile = true;
                            _printDoc.PrinterSettings.PrintFileName = dlg.FileName;
                            _printDoc.Print();
                            _printDoc.PrinterSettings.PrintToFile = false;
                            MessageBox.Show("Exported PDF: " + dlg.FileName, "CUSC OFFICE", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                    return;
                }
            }
            PrintWithDialog();
        }

        private void PrintDoc_PrintPage(object sender, PrintPageEventArgs e)
        {
            string text = Editor.Text;
            Font font = Editor.Font;
            int charsFitted, linesFilled;
            e.Graphics.MeasureString(text.Substring(_printCharIndex), font, e.MarginBounds.Size, StringFormat.GenericTypographic, out charsFitted, out linesFilled);
            e.Graphics.DrawString(text.Substring(_printCharIndex, charsFitted), font, Brushes.Black, e.MarginBounds, StringFormat.GenericTypographic);
            _printCharIndex += charsFitted;
            e.HasMorePages = _printCharIndex < text.Length;
        }

        public string GetStatusSummary()
        {
            string t = Editor.Text.Trim();
            int words = string.IsNullOrEmpty(t) ? 0 : t.Split(new[] { ' ', '\r', '\n', '\t' }, StringSplitOptions.RemoveEmptyEntries).Length;
            return string.Format("{0}  |  Words: {1}  |  {2} {3}  |  Zoom: {4}%",
                DocumentTitle, words, PaperSizeName, IsLandscape ? "Landscape" : "Portrait", ZoomPercent);
        }
    }
}
