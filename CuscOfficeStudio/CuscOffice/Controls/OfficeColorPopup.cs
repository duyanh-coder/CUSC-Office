using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace CuscOffice.Controls
{
    public class OfficeColorPopup : Form
    {
        private static readonly List<Color> RecentColors = new List<Color>
        {
            Color.FromArgb(24, 90, 189),
            Color.FromArgb(16, 124, 65),
            Color.Yellow,
            Color.Red,
            Color.Black,
            Color.WhiteSmoke
        };

        private static readonly string[] HexPalette =
        {
            "#000000","#1f1f1f","#333333","#4d4d4d","#666666","#808080","#999999","#b3b3b3","#cccccc","#e6e6e6","#f2f2f2","#ffffff",
            "#ffff00","#ffc000","#ff6600","#ff3300","#ff0000","#c00040","#800080","#503291","#185abd","#0f766e","#107c41","#70ad47",
            "#fff9cc","#ffe699","#ffd9b3","#ffccb3","#ffcccc","#f2ccd9","#e6cce6","#d9d2e9","#cfe2f3","#cce6e4","#d9ead3","#e2efda",
            "#fff299","#ffd966","#ffbf80","#ff9980","#ff9999","#e699b3","#cc99cc","#b4a7d6","#9fc5e8","#99ccc8","#b6d7a8","#c6e0b4",
            "#ffeb66","#ffcc33","#ffa64d","#ff664d","#ff6666","#d9668c","#b366b3","#8e7cc3","#6fa8dc","#66b2ac","#93c47d","#a9d08e",
            "#e6c200","#cc9900","#cc5200","#cc2900","#cc0000","#990033","#660066","#351c75","#103f91","#0b534d","#0b532b","#548235"
        };

        public Color SelectedColor { get; private set; }
        public bool IsAutomatic { get; private set; }

        public OfficeColorPopup(string title, Color defaultResetColor, Action<Color> onPick)
        {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            Size = new Size(244, 286);
            ShowInTaskbar = false;

            var border = new Panel { Dock = DockStyle.Fill, Padding = new Padding(8), BorderStyle = BorderStyle.FixedSingle };
            Controls.Add(border);

            var lblTitle = new Label { Text = title, Font = new Font("Segoe UI", 9F, FontStyle.Bold), Location = new Point(8, 6), AutoSize = true };
            border.Controls.Add(lblTitle);

            var btnAuto = new Button
            {
                Text = "  /   Automatic / No Color",
                TextAlign = ContentAlignment.MiddleLeft,
                Location = new Point(8, 28),
                Size = new Size(224, 26),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(248, 248, 248)
            };
            btnAuto.FlatAppearance.BorderColor = Color.LightGray;
            btnAuto.Click += (s, e) =>
            {
                IsAutomatic = true;
                SelectedColor = defaultResetColor;
                if (onPick != null) onPick(defaultResetColor);
                Close();
            };
            border.Controls.Add(btnAuto);

            int startY = 62;
            for (int i = 0; i < HexPalette.Length; i++)
            {
                int row = i / 12;
                int col = i % 12;
                Color c = ColorTranslator.FromHtml(HexPalette[i]);
                var sw = new Button
                {
                    BackColor = c,
                    FlatStyle = FlatStyle.Flat,
                    Location = new Point(8 + col * 19, startY + row * 19),
                    Size = new Size(17, 17),
                    Text = ""
                };
                sw.FlatAppearance.BorderColor = Color.FromArgb(200, 200, 200);
                sw.Click += (s, e) =>
                {
                    Pick(c, onPick);
                };
                border.Controls.Add(sw);
            }

            var lblRecent = new Label { Text = "Recent", Font = new Font("Segoe UI", 8F, FontStyle.Bold), ForeColor = Color.DimGray, Location = new Point(8, 182), AutoSize = true };
            border.Controls.Add(lblRecent);

            for (int i = 0; i < Math.Min(8, RecentColors.Count); i++)
            {
                Color c = RecentColors[i];
                var sw = new Button
                {
                    BackColor = c,
                    FlatStyle = FlatStyle.Flat,
                    Location = new Point(8 + i * 21, 202),
                    Size = new Size(18, 18),
                    Text = ""
                };
                sw.FlatAppearance.BorderColor = Color.Gray;
                sw.Click += (s, e) => Pick(c, onPick);
                border.Controls.Add(sw);
            }

            var btnCustom = new Button
            {
                Text = "Custom Color...",
                TextAlign = ContentAlignment.MiddleLeft,
                FlatStyle = FlatStyle.Flat,
                Location = new Point(8, 232),
                Size = new Size(224, 28)
            };
            btnCustom.FlatAppearance.BorderColor = Color.LightGray;
            btnCustom.Click += (s, e) =>
            {
                using (var dlg = new ColorDialog())
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        Pick(dlg.Color, onPick);
                    }
                }
            };
            border.Controls.Add(btnCustom);

            Deactivate += (s, e) => { try { Close(); } catch { } };
        }

        private void Pick(Color c, Action<Color> onPick)
        {
            SelectedColor = c;
            RecentColors.Remove(c);
            RecentColors.Insert(0, c);
            if (RecentColors.Count > 8) RecentColors.RemoveAt(8);
            if (onPick != null) onPick(c);
            Close();
        }
    }
}
