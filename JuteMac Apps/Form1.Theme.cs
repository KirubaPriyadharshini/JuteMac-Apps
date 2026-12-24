using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Look and feel of the dashboard. The colours are taken from the JuteMac logo:
    // coral (#FF7E68) and blue (#07689F). Layout lives in Form1.Designer.cs;
    // this file only colours, fonts and draws.
    public partial class Form1
    {
        // ---- Palette -------------------------------------------------------
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueDark = ColorTranslator.FromHtml("#055583");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color RowLine = ColorTranslator.FromHtml("#EAF0F4");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");
        private static readonly Color LockedBack = ColorTranslator.FromHtml("#EDF1F5");

        // Sidebar menu: deep blue panel, light text, coral for the open page.
        private static readonly Color SidebarBack = ColorTranslator.FromHtml("#06476B");
        private static readonly Color SidebarDeep = ColorTranslator.FromHtml("#043752");
        private static readonly Color NavHover = ColorTranslator.FromHtml("#0B6190");
        private static readonly Color NavText = ColorTranslator.FromHtml("#D3E6F2");

        // ---- Fonts ---------------------------------------------------------
        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontSection = new Font("Segoe UI Semibold", 9F);
        private readonly Font fontPageTitle = new Font("Segoe UI Semibold", 16F);
        private readonly Font fontCardTitle = new Font("Segoe UI Semibold", 11F);
        private readonly Font fontKpiValue = new Font("Segoe UI Semibold", 16F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);
        private readonly Font fontNav = new Font("Segoe UI", 10.5F);
        private readonly Font fontNavActive = new Font("Segoe UI Semibold", 10.5F);
        private readonly Font fontTab = new Font("Segoe UI Semibold", 10F);
        private readonly Font fontList = new Font("Segoe UI", 10F);
        private readonly Font fontListBold = new Font("Segoe UI Semibold", 10F);
        private readonly Font fontSmall = new Font("Segoe UI", 8.5F);
        private readonly Font fontTotal = new Font("Segoe UI Semibold", 11F);

        private readonly Dictionary<Panel, Color> cardAccents = new Dictionary<Panel, Color>();
        private Button activeNav;

        private void ApplyTheme()
        {
            SuspendLayout();

            Text = "JuteMac";
            BackColor = AppBack;
            ForeColor = TextDark;
            DoubleBuffered = true;

            ThemeSidebarAndHeader();
            ThemeCards();
            ThemeForm();
            ThemeGrid(dgvQuotation);
            ThemeList();

            ResumeLayout(true);
        }

        // ---- Sidebar and header -------------------------------------------

        private void ThemeSidebarAndHeader()
        {
            panelSidebar.BackColor = SidebarBack;

            picLogo.BackColor = Color.White;
            picLogo.Image = LoadLogo();

            StyleNavButton(btnNavQuotation);
            StyleNavButton(btnNavSpareList);
            StyleNavButton(btnNavProcurement);

            lblSidebarFooter.Font = fontSmall;
            lblSidebarFooter.ForeColor = Color.FromArgb(143, 181, 206);
            lblSidebarFooter.BackColor = SidebarDeep;

            panelHeader.BackColor = BlueColor;
            panelHeader.Paint += (s, e) =>
            {
                using (var brush = new SolidBrush(Coral))
                {
                    e.Graphics.FillRectangle(brush, 0, panelHeader.Height - 3, panelHeader.Width, 3);
                }
            };
            panelHeader.Resize += (s, e) => panelHeader.Invalidate();

            lblPageTitle.Font = fontPageTitle;
            lblPageTitle.ForeColor = Color.White;
            lblPageSubtitle.Font = fontBase;
            lblPageSubtitle.ForeColor = Color.FromArgb(207, 228, 242);
            lblToday.Font = fontBase;
            lblToday.ForeColor = Color.White;
            lblToday.Text = DateTime.Now.ToString("dddd, dd MMMM yyyy");

            panelContent.BackColor = AppBack;
        }

        private Image LoadLogo()
        {
            try
            {
                var bytes = Convert.FromBase64String(string.Concat(LogoParts));
                using (var ms = new MemoryStream(bytes))
                using (var img = Image.FromStream(ms))
                {
                    // Copy so the image does not depend on the stream staying open.
                    return new Bitmap(img);
                }
            }
            catch
            {
                return null;
            }
        }

        private void StyleNavButton(Button b)
        {
            b.UseVisualStyleBackColor = false;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = NavHover;
            b.FlatAppearance.MouseDownBackColor = NavHover;
            b.BackColor = SidebarBack;
            b.ForeColor = NavText;
            b.Font = fontNav;
            b.TextAlign = ContentAlignment.MiddleLeft;
            b.Padding = new Padding(26, 0, 0, 0);
            b.Cursor = Cursors.Hand;
            b.TabStop = false;
            b.Paint += (s, e) =>
            {
                // A thin line under each item keeps the entries apart; the open page is a solid coral block.
                if (!ReferenceEquals(s, activeNav))
                {
                    using (var pen = new Pen(Color.FromArgb(40, 255, 255, 255)))
                    {
                        e.Graphics.DrawLine(pen, 18, b.Height - 1, b.Width - 18, b.Height - 1);
                    }
                }
            };
        }

        private void SetActiveNav(Button active)
        {
            activeNav = active;
            foreach (var b in new[] { btnNavContacts, btnNavSpareList, btnNavQuotation, btnNavPurchaseOrder, btnNavInvoice, btnNavExpense, btnNavProcurement })
            {
                bool on = ReferenceEquals(b, active);
                b.BackColor = on ? Coral : SidebarBack;
                b.FlatAppearance.MouseOverBackColor = on ? CoralDark : NavHover;
                b.FlatAppearance.MouseDownBackColor = on ? CoralDark : NavHover;
                b.ForeColor = on ? Color.White : NavText;
                b.Font = on ? fontNavActive : fontNav;
                b.Invalidate();
            }
        }

        // ---- Cards ---------------------------------------------------------

        private void ThemeCards()
        {
            StyleCard(cardKpi1, BlueColor);
            StyleCard(cardKpi2, Coral);
            StyleCard(cardKpi3, BlueColor);
            StyleCard(cardKpi4, Coral);
            StyleCard(cardList, null);
            StyleCard(cardForm, null);
            StyleCard(cardPreview, null);

            var kpiTitles = new[] { lblKpi1Title, lblKpi2Title, lblKpi3Title, lblKpi4Title };
            foreach (var l in kpiTitles)
            {
                l.Font = fontLabel;
                l.ForeColor = TextMuted;
            }

            var kpiValues = new[] { lblKpi1Value, lblKpi2Value, lblKpi3Value, lblKpi4Value };
            foreach (var l in kpiValues)
            {
                l.Font = fontKpiValue;
                l.ForeColor = TextDark;
                l.AutoEllipsis = true;
            }
            lblKpi3Value.ForeColor = BlueColor;

            lblQuotationList.Font = fontCardTitle;
            lblQuotationList.ForeColor = BlueColor;
            lblPreviewStatus.Font = fontSection;
            lblPreviewStatus.ForeColor = BlueColor;

            StyleSecondaryButton(btRefresh);
            StyleSecondaryButton(btOpenDoc);

            lblProcurement.Font = fontPageTitle;
            lblProcurement.ForeColor = TextMuted;
        }

        private void StyleCard(Panel card, Color? accent)
        {
            card.BackColor = Color.White;
            if (accent.HasValue)
            {
                cardAccents[card] = accent.Value;
            }
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
                Color color;
                if (cardAccents.TryGetValue(card, out color))
                {
                    using (var brush = new SolidBrush(color))
                    {
                        e.Graphics.FillRectangle(brush, 0, 0, 5, card.Height);
                    }
                }
            };
            card.Resize += (s, e) => card.Invalidate();
        }

        // ---- Create / edit form -------------------------------------------

        private void ThemeForm()
        {
            // Tab header: blue text with a coral underline on the open tab.
            tabControl1.DrawItem += TabControl_DrawItem;
            tabQuotation.UseVisualStyleBackColor = false;
            tabQuotation.BackColor = Color.White;
            panel1.BackColor = Color.White;
            panel2.BackColor = Color.White;
            panel3.BackColor = Color.White;
            panel4.BackColor = Color.White;

            var fieldLabels = new[] { label1, label2, label3, label4, label5, label6, label7, label8, label9 };
            foreach (var l in fieldLabels)
            {
                l.Font = fontLabel;
                l.ForeColor = TextMuted;
            }
            lblSectionAddItem.Font = fontSection;
            lblSectionAddItem.ForeColor = CoralDark;

            var textBoxes = new[] { tbQuotation, tbIndentNo, tbItemCode, tbQuantity, tbRate };
            foreach (var t in textBoxes)
            {
                t.BorderStyle = BorderStyle.FixedSingle;
                t.Font = fontInput;
                t.BackColor = Color.White;
                t.ForeColor = TextDark;
            }
            var richBoxes = new[] { tbName, rtbDesc };
            foreach (var r in richBoxes)
            {
                r.BorderStyle = BorderStyle.FixedSingle;
                r.Font = fontInput;
                r.BackColor = Color.White;
                r.ForeColor = TextDark;
            }
            dtpQuotation.Font = fontInput;
            dtpIndentDate.Font = fontInput;

            lblGrandTotal.Font = fontTotal;
            lblGrandTotal.ForeColor = BlueColor;

            StylePrimaryButton(btAdd);
            StylePrimaryButton(btCreate);
            StyleSecondaryButton(btNew);
        }

        private void TabControl_DrawItem(object sender, DrawItemEventArgs e)
        {
            var tabs = (TabControl)sender;
            var rect = tabs.GetTabRect(e.Index);
            bool selected = e.Index == tabs.SelectedIndex;

            using (var back = new SolidBrush(Color.White))
            {
                e.Graphics.FillRectangle(back, rect);
            }
            TextRenderer.DrawText(e.Graphics, tabs.TabPages[e.Index].Text, fontTab, rect,
                selected ? BlueColor : TextMuted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            if (selected)
            {
                using (var underline = new SolidBrush(Coral))
                {
                    e.Graphics.FillRectangle(underline, rect.Left + 10, rect.Bottom - 5, rect.Width - 20, 3);
                }
            }
        }

        private void StylePrimaryButton(Button b)
        {
            b.UseVisualStyleBackColor = false;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = CoralDark;
            b.FlatAppearance.MouseDownBackColor = CoralDark;
            b.BackColor = Coral;
            b.ForeColor = Color.White;
            b.Font = fontButton;
            b.Cursor = Cursors.Hand;
        }

        private void StyleSecondaryButton(Button b)
        {
            b.UseVisualStyleBackColor = false;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = BlueColor;
            b.FlatAppearance.MouseOverBackColor = BlueTint;
            b.FlatAppearance.MouseDownBackColor = BlueTint;
            b.BackColor = Color.White;
            b.ForeColor = BlueColor;
            b.Font = fontButton;
            b.Cursor = Cursors.Hand;
        }

        // ---- Grid ----------------------------------------------------------

        private void ThemeGrid(DataGridView g)
        {
            g.BorderStyle = BorderStyle.None;
            g.BackgroundColor = Color.White;
            g.EnableHeadersVisualStyles = false;
            g.RowHeadersVisible = false;
            g.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            g.AllowUserToResizeRows = false;

            g.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            g.ColumnHeadersHeight = 38;
            var header = g.ColumnHeadersDefaultCellStyle;
            header.BackColor = BlueColor;
            header.ForeColor = Color.White;
            header.SelectionBackColor = BlueColor;
            header.SelectionForeColor = Color.White;
            header.Font = fontSection;
            header.Alignment = DataGridViewContentAlignment.MiddleLeft;
            header.Padding = new Padding(6, 0, 6, 0);

            g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            g.GridColor = RowLine;
            var cells = g.DefaultCellStyle;
            cells.BackColor = Color.White;
            cells.ForeColor = TextDark;
            cells.Font = fontList;
            cells.SelectionBackColor = BlueTint;
            cells.SelectionForeColor = TextDark;
            cells.Padding = new Padding(6, 4, 6, 4);

            var alt = g.AlternatingRowsDefaultCellStyle;
            alt.BackColor = Color.FromArgb(247, 250, 252);
            alt.SelectionBackColor = BlueTint;
            alt.SelectionForeColor = TextDark;

            // Long descriptions wrap onto several lines; numbers line up on the right.
            Desc.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            foreach (var column in new[] { Qty, Rate, TotalPrice })
            {
                column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                column.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;
            }
        }

        // ---- Saved quotations list ----------------------------------------

        private void ThemeList()
        {
            lstQuotations.BorderStyle = BorderStyle.None;
            lstQuotations.BackColor = Color.White;
            lstQuotations.DrawItem += lstQuotations_DrawItem;
        }

        private void lstQuotations_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0)
            {
                return;
            }
            var item = lstQuotations.Items[e.Index] as QuotationFile;
            if (item == null)
            {
                return;
            }

            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            var bounds = e.Bounds;

            using (var back = new SolidBrush(selected ? BlueTint : Color.White))
            {
                e.Graphics.FillRectangle(back, bounds);
            }
            if (selected)
            {
                using (var bar = new SolidBrush(Coral))
                {
                    e.Graphics.FillRectangle(bar, bounds.Left, bounds.Top, 4, bounds.Height);
                }
            }
            using (var line = new Pen(RowLine))
            {
                e.Graphics.DrawLine(line, bounds.Left + 4, bounds.Bottom - 1, bounds.Right - 4, bounds.Bottom - 1);
            }

            const int dateWidth = 84;
            var nameRect = new Rectangle(bounds.Left + 14, bounds.Top, bounds.Width - 14 - dateWidth - 6, bounds.Height);
            var dateRect = new Rectangle(bounds.Right - dateWidth - 4, bounds.Top, dateWidth, bounds.Height);

            TextRenderer.DrawText(e.Graphics, item.Name, selected ? fontListBold : fontList, nameRect,
                selected ? BlueColor : TextDark,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
            TextRenderer.DrawText(e.Graphics, item.Modified.ToString("dd MMM yy"), fontSmall, dateRect, TextMuted,
                TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
        }
    }
}