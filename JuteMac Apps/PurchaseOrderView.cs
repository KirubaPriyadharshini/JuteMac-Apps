using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Purchase Order" page. Two parts, switched with the buttons at the top:
    //   Dashboard        - purchase orders per client, the open ones, and what is still pending (this file)
    //   Purchase Orders  - add a PDF for a client, see the folders, and track every item (PurchaseOrderView.Orders.cs)
    // Built in code, in the same style as the rest of the dashboard.
    public partial class PurchaseOrderView : UserControl
    {
        // ---- Palette (same colours as Form1.Theme.cs) ----------------------
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color RowLine = ColorTranslator.FromHtml("#EAF0F4");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");
        private static readonly Color Success = ColorTranslator.FromHtml("#2E8B57");

        // The folder structure:  Purchase Order \ <client> \ <pdf files>   and   Purchase Order \ <client> \ Completed \ <pdf files>
        public static readonly string RootFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Purchase Order");
        public const string CompletedFolderName = "Completed";

        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontSection = new Font("Segoe UI Semibold", 9F);
        private readonly Font fontCardTitle = new Font("Segoe UI Semibold", 11F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);
        private readonly Font fontKpi = new Font("Segoe UI Semibold", 22F);

        private readonly PurchaseOrderRepository repo = new PurchaseOrderRepository();
        private readonly ToolTip tips = new ToolTip();

        private Panel pageHost, dashboardPage, ordersPage;
        private Button btnTabDashboard, btnTabOrders;
        private bool dbReady;
        private bool errorShown;
        private List<Party> clients = new List<Party>();

        public PurchaseOrderView()
        {
            Dock = DockStyle.Fill;
            BackColor = AppBack;
            Font = fontBase;
            DoubleBuffered = true;

            pageHost = new Panel { Dock = DockStyle.Fill, BackColor = AppBack, Padding = new Padding(0, 10, 0, 0) };
            dashboardPage = BuildDashboard();
            ordersPage = BuildOrdersPage();
            pageHost.Controls.Add(dashboardPage);
            pageHost.Controls.Add(ordersPage);

            Controls.Add(pageHost);
            Controls.Add(BuildTabBar());        // added last: laid out first, on top
            ShowPage(true);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                DeletePreviewFiles();
                tips.Dispose();
            }
            base.Dispose(disposing);
        }

        // Loads everything every time the page is shown.
        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible && !DesignMode)
            {
                LoadAll();
            }
            else if (!Visible && dbReady)
            {
                AskToSaveOnLeave();
            }
        }

        private void LoadAll()
        {
            try
            {
                if (!dbReady)
                {
                    repo.EnsureDatabase();
                    dbReady = true;
                }
                var clientRepo = new PartyRepository(PartyKind.Client);
                clientRepo.EnsureDatabase();
                clients = clientRepo.GetAll();
                EnsureFolders();
                errorShown = false;
            }
            catch (Exception ex)
            {
                ShowError("The purchase order data could not be opened:\n\n" + ex.Message +
                          "\n\nDatabase file: " + SpareListRepository.DbPath);
                return;
            }

            FillClientCombo();
            RefreshTree();
            RefreshDashboard();
        }

        // Purchase Order\<client>\Completed for every client, so the structure is there before the first file arrives.
        private void EnsureFolders()
        {
            Directory.CreateDirectory(RootFolder);
            foreach (var client in clients)
            {
                Directory.CreateDirectory(Path.Combine(ClientFolder(client.Name), CompletedFolderName));
            }
        }

        public static string ClientFolder(string clientName)
        {
            return Path.Combine(RootFolder, SafeFolderName(clientName));
        }

        private static string SafeFolderName(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var chars = (name ?? "").Trim().Select(c => invalid.Contains(c) ? '_' : c).ToArray();
            var safe = new string(chars).Trim().TrimEnd('.', ' ');
            return safe.Length == 0 ? "Client" : safe;
        }

        private void ShowError(string message)
        {
            if (errorShown)
            {
                return;
            }
            errorShown = true;
            MessageBox.Show(this, message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        // ==================================================================
        // Switch between the two parts
        // ==================================================================

        // A horizontal menu: the two parts as tabs, the open one underlined in coral.
        private Panel BuildTabBar()
        {
            var bar = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = AppBack };
            btnTabDashboard = NewTab("Dashboard", 130);
            btnTabDashboard.Location = new Point(0, 0);
            btnTabDashboard.Click += (s, e) => ShowPage(true);
            btnTabOrders = NewTab("Purchase Orders", 170);
            btnTabOrders.Location = new Point(130, 0);
            btnTabOrders.Click += (s, e) => ShowPage(false);

            var line = new Panel { Dock = DockStyle.Bottom, Height = 1, BackColor = CardBorder };
            bar.Controls.Add(btnTabDashboard);
            bar.Controls.Add(btnTabOrders);
            bar.Controls.Add(line);
            line.SendToBack();
            return bar;
        }

        private Button NewTab(string text, int width)
        {
            var tab = new Button
            {
                Text = text,
                Size = new Size(width, 45),
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI Semibold", 10.5F),
                BackColor = AppBack,
                ForeColor = TextMuted,
                Cursor = Cursors.Hand,
                TabStop = false
            };
            tab.FlatAppearance.BorderSize = 0;
            tab.FlatAppearance.MouseOverBackColor = BlueTint;
            tab.FlatAppearance.MouseDownBackColor = BlueTint;
            tab.Paint += (s, e) =>
            {
                if (tab.Tag is bool && (bool)tab.Tag)
                {
                    using (var brush = new SolidBrush(Coral))
                    {
                        e.Graphics.FillRectangle(brush, 0, tab.Height - 3, tab.Width, 3);
                    }
                }
            };
            return tab;
        }

        private void MarkTab(Button tab, bool active)
        {
            tab.Tag = active;
            tab.ForeColor = active ? BlueColor : TextMuted;
            tab.Invalidate();
        }

        private void ShowPage(bool dashboard)
        {
            if (dashboard && !ConfirmDiscard())
            {
                return;
            }
            dashboardPage.Visible = dashboard;
            ordersPage.Visible = !dashboard;
            MarkTab(btnTabDashboard, dashboard);
            MarkTab(btnTabOrders, !dashboard);
            if (dashboard && dbReady)
            {
                RefreshDashboard();
            }
        }

        // ==================================================================
        // Shared helpers
        // ==================================================================

        private Panel NewCard()
        {
            var card = new Panel { BackColor = Color.White };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            card.Resize += (s, e) => card.Invalidate();
            return card;
        }

        private Label NewCardTitle(string text)
        {
            return new Label
            {
                Text = text,
                Dock = DockStyle.Top,
                Height = 30,
                Font = fontCardTitle,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft
            };
        }

        private Button NewButton(string text, bool primary)
        {
            var b = new Button
            {
                Text = text,
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                Font = fontButton,
                Cursor = Cursors.Hand
            };
            StyleButton(b, primary);
            return b;
        }

        private void StyleButton(Button b, bool primary)
        {
            if (primary)
            {
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = CoralDark;
                b.FlatAppearance.MouseDownBackColor = CoralDark;
                b.BackColor = Coral;
                b.ForeColor = Color.White;
            }
            else
            {
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = BlueColor;
                b.FlatAppearance.MouseOverBackColor = BlueTint;
                b.FlatAppearance.MouseDownBackColor = BlueTint;
                b.BackColor = Color.White;
                b.ForeColor = BlueColor;
            }
        }

        // The Save button: green when there is something to save, flat grey when there is not.
        private static readonly Color SaveGreen = ColorTranslator.FromHtml("#2E8B57");
        private static readonly Color SaveGreenDark = ColorTranslator.FromHtml("#256F46");
        private static readonly Color Locked = ColorTranslator.FromHtml("#EDF1F5");

        private void StyleSaveButton(Button b)
        {
            b.UseVisualStyleBackColor = false;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = SaveGreenDark;
            b.FlatAppearance.MouseDownBackColor = SaveGreenDark;
            EventHandler apply = (s, e) =>
            {
                b.BackColor = b.Enabled ? SaveGreen : Locked;
                b.ForeColor = b.Enabled ? Color.White : TextMuted;
                b.Cursor = b.Enabled ? Cursors.Hand : Cursors.Default;
            };
            b.EnabledChanged += apply;
            apply(b, EventArgs.Empty);
        }

        // The look of every grid on this page.
        private void StyleGrid(DataGridView grid)
        {
            grid.AutoGenerateColumns = false;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.AllowUserToResizeRows = false;
            grid.AllowUserToOrderColumns = false;
            grid.RowHeadersVisible = false;
            grid.BorderStyle = BorderStyle.None;
            grid.BackgroundColor = Color.White;
            grid.EnableHeadersVisualStyles = false;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;      // rows grow to show all the wrapped text

            grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            var header = grid.ColumnHeadersDefaultCellStyle;
            header.BackColor = BlueColor;
            header.ForeColor = Color.White;
            header.SelectionBackColor = BlueColor;
            header.SelectionForeColor = Color.White;
            header.Font = fontSection;
            header.Alignment = DataGridViewContentAlignment.MiddleLeft;
            header.WrapMode = DataGridViewTriState.True;
            header.Padding = new Padding(4, 6, 4, 6);

            grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            grid.GridColor = RowLine;
            grid.RowTemplate.MinimumHeight = 28;
            var cells = grid.DefaultCellStyle;
            cells.BackColor = Color.White;
            cells.ForeColor = TextDark;
            cells.Font = fontBase;
            cells.SelectionBackColor = BlueTint;
            cells.SelectionForeColor = TextDark;
            cells.WrapMode = DataGridViewTriState.True;
            cells.Padding = new Padding(4, 3, 4, 3);
            cells.Alignment = DataGridViewContentAlignment.TopLeft;

            var alt = grid.AlternatingRowsDefaultCellStyle;
            alt.BackColor = Color.FromArgb(247, 250, 252);
            alt.SelectionBackColor = BlueTint;
            alt.SelectionForeColor = TextDark;
        }

        private DataGridViewTextBoxColumn TextColumn(string name, string header, float weight, bool right)
        {
            var col = new DataGridViewTextBoxColumn
            {
                Name = name,
                HeaderText = header,
                FillWeight = weight,
                MinimumWidth = 40,
                ReadOnly = true,
                SortMode = DataGridViewColumnSortMode.NotSortable
            };
            if (right)
            {
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
                col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;
            }
            return col;
        }

        private static string FormatQty(double value)
        {
            return value.ToString("0.####", CultureInfo.CurrentCulture);
        }

        private static string FormatQty(double? value)
        {
            return value.HasValue ? FormatQty(value.Value) : "-";
        }

        private static string FormatDate(string stored)
        {
            DateTime when;
            if (DateTime.TryParse(stored, CultureInfo.InvariantCulture, DateTimeStyles.None, out when))
            {
                return when.ToString("dd MMM yyyy", CultureInfo.CurrentCulture);
            }
            return stored;
        }

        private Color StatusColor(string status)
        {
            switch (status)
            {
                case PoStatus.Completed: return Success;
                case PoStatus.InProgress: return BlueColor;
                case PoStatus.Dispatched: return CoralDark;
                case PoStatus.InvoiceGenerated: return Color.FromArgb(0, 128, 128);
                default: return TextMuted;
            }
        }
    }
}