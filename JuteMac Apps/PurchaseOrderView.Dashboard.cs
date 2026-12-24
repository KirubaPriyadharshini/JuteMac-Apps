using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The dashboard part of the Purchase Order page.
    public partial class PurchaseOrderView
    {
        private Label lblKpiTotal, lblKpiOpen, lblKpiDone, lblKpiPending;
        private ClientBars clientBars;
        private DataGridView dgvOpen, dgvPending;
        private TextBox tbDashSearch;
        private Label lblPendingFilter, lblPendingTitle, lblOrdersTitle;
        private Button btnShowAllPending, btnViewPrev, btnViewNext;
        private int dashView;                       // 0 = open, 1 = dispatched, 2 = invoiced
        private List<PoDashItem> dashItems = new List<PoDashItem>();
        private long? pendingFilterPoId;        // the open purchase order chosen in the list (null = all open orders)
        private bool fillingDashboard;

        private Panel BuildDashboard()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = AppBack };

            var rows = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = AppBack
            };
            rows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            rows.RowStyles.Add(new RowStyle(SizeType.Absolute, 98F));
            rows.RowStyles.Add(new RowStyle(SizeType.Percent, 40F));
            rows.RowStyles.Add(new RowStyle(SizeType.Percent, 60F));

            // ---- row 1: four numbers ----
            var kpis = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 1, BackColor = AppBack, Margin = new Padding(0) };
            for (int i = 0; i < 4; i++)
            {
                kpis.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            }
            kpis.Controls.Add(MakeKpi("PURCHASE ORDERS RECEIVED", BlueColor, out lblKpiTotal), 0, 0);
            kpis.Controls.Add(MakeKpi("OPEN", CoralDark, out lblKpiOpen), 1, 0);
            kpis.Controls.Add(MakeKpi("COMPLETED", Success, out lblKpiDone), 2, 0);
            kpis.Controls.Add(MakeKpi("ITEMS STILL PENDING", TextDark, out lblKpiPending), 3, 0);
            rows.Controls.Add(kpis, 0, 0);

            // ---- row 2: by client | open purchase orders ----
            var middle = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, BackColor = AppBack, Margin = new Padding(0, 0, 0, 10) };
            middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42F));
            middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58F));

            var clientCard = NewCard();
            clientCard.Dock = DockStyle.Fill;
            clientCard.Margin = new Padding(0, 0, 10, 0);
            clientCard.Padding = new Padding(14, 8, 14, 10);
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.White };
            clientBars = new ClientBars(this) { Dock = DockStyle.Top, Height = 60 };
            scroll.Controls.Add(clientBars);
            clientCard.Controls.Add(scroll);
            clientCard.Controls.Add(NewCardTitle("Purchase orders received from each client"));
            middle.Controls.Add(clientCard, 0, 0);

            var openCard = NewCard();
            openCard.Dock = DockStyle.Fill;
            openCard.Padding = new Padding(14, 8, 14, 10);
            dgvOpen = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect };
            StyleGrid(dgvOpen);
            dgvOpen.Columns.Add(TextColumn("oClient", "Client", 90, false));
            dgvOpen.Columns.Add(TextColumn("oFile", "Purchase order", 150, false));
            dgvOpen.Columns.Add(TextColumn("oReceived", "Received", 70, false));
            dgvOpen.Columns.Add(TextColumn("oItems", "Items done", 60, true));
            dgvOpen.Columns.Add(TextColumn("oProgress", "Progress", 55, true));
            dgvOpen.SelectionChanged += (s, e) => OpenOrderSelected();
            dgvOpen.CellDoubleClick += (s, e) => OpenOrderDoubleClicked(e.RowIndex);
            tips.SetToolTip(dgvOpen, "Click an order to list only its items. Double-click to open it.");
            openCard.Controls.Add(dgvOpen);
            lblOrdersTitle = NewCardTitle("Open purchase orders");
            openCard.Controls.Add(lblOrdersTitle);
            middle.Controls.Add(openCard, 1, 0);
            rows.Controls.Add(middle, 0, 1);

            // ---- row 3: pending items ----
            var pendingCard = NewCard();
            pendingCard.Dock = DockStyle.Fill;
            pendingCard.Margin = new Padding(0);
            pendingCard.Padding = new Padding(14, 8, 14, 10);
            dgvPending = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect };
            StyleGrid(dgvPending);
            dgvPending.Columns.Add(TextColumn("pClient", "Client", 70, false));
            dgvPending.Columns.Add(TextColumn("pFile", "Purchase order", 110, false));
            dgvPending.Columns.Add(TextColumn("pItem", "Item", 200, false));
            dgvPending.Columns.Add(TextColumn("pOrdered", "Ordered", 50, true));
            dgvPending.Columns.Add(TextColumn("pDone", "Completed", 55, true));
            dgvPending.Columns.Add(TextColumn("pInvoiced", "Invoiced", 50, true));
            dgvPending.Columns.Add(TextColumn("pDispatched", "Dispatched", 55, true));
            dgvPending.Columns.Add(TextColumn("pPending", "Pending", 50, true));
            dgvPending.Columns.Add(TextColumn("pStatus", "Status", 90, false));
            dgvPending.CellFormatting += (s, e) =>
            {
                if (e.RowIndex >= 0 && dgvPending.Columns[e.ColumnIndex].Name == "pStatus")
                {
                    var item = dgvPending.Rows[e.RowIndex].Tag as PoDashItem;
                    if (item != null && item.Statuses.Count > 0)
                    {
                        e.CellStyle.ForeColor = StatusColor(item.Statuses[0]);
                    }
                }
            };

            var pendingHeader = new Panel { Dock = DockStyle.Top, Height = 34, BackColor = Color.White };
            btnShowAllPending = NewButton("Show all orders", false);
            btnShowAllPending.Dock = DockStyle.Right;
            btnShowAllPending.Width = 170;
            btnShowAllPending.Height = 28;
            btnShowAllPending.Click += (s, e) =>
            {
                pendingFilterPoId = null;
                dgvOpen.ClearSelection();
                FillPending();
            };
            lblPendingFilter = new Label
            {
                Dock = DockStyle.Fill,
                Font = fontBase,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };
            lblPendingTitle = new Label
            {
                Dock = DockStyle.Left,
                Width = 360,
                Text = "Open items - not started or in progress",
                Font = fontCardTitle,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft
            };
            // < and > scroll over the open, dispatched and invoiced items
            var viewNav = new Panel { Dock = DockStyle.Left, Width = 70, BackColor = Color.White };
            btnViewPrev = NewButton("<", false);
            btnViewNext = NewButton(">", false);
            btnViewPrev.SetBounds(0, 3, 32, 28);
            btnViewNext.SetBounds(36, 3, 32, 28);
            btnViewPrev.Click += (s, e) => ChangeView(-1);
            btnViewNext.Click += (s, e) => ChangeView(1);
            tips.SetToolTip(btnViewPrev, "Previous: open, dispatched, invoiced");
            tips.SetToolTip(btnViewNext, "Next: open, dispatched, invoiced");
            viewNav.Controls.Add(btnViewPrev);
            viewNav.Controls.Add(btnViewNext);
            pendingHeader.Controls.Add(lblPendingFilter);
            tbDashSearch = new TextBox { Dock = DockStyle.Right, Width = 240, Font = fontInput, BorderStyle = BorderStyle.FixedSingle };
            tbDashSearch.HandleCreated += (s, e) => SendMessage(tbDashSearch.Handle, 0x1501, (IntPtr)1, "Search item code / description...");
            tbDashSearch.TextChanged += (s, e) => RefreshDashboard();
            tips.SetToolTip(tbDashSearch, "Shows only the items (and the orders) that have these words in the item code or description.");
            pendingHeader.Controls.Add(tbDashSearch);
            pendingHeader.Controls.Add(btnShowAllPending);
            pendingHeader.Controls.Add(lblPendingTitle);
            pendingHeader.Controls.Add(viewNav);
            pendingCard.Controls.Add(dgvPending);
            pendingCard.Controls.Add(pendingHeader);
            rows.Controls.Add(pendingCard, 0, 2);

            page.Controls.Add(rows);
            return page;
        }

        private Panel MakeKpi(string title, Color valueColor, out Label valueLabel)
        {
            var card = NewCard();
            card.Dock = DockStyle.Fill;
            card.Margin = new Padding(0, 0, 10, 10);
            card.Padding = new Padding(16, 10, 10, 6);

            valueLabel = new Label
            {
                Dock = DockStyle.Fill,
                Font = fontKpi,
                ForeColor = valueColor,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "0"
            };
            var titleLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 20,
                Font = fontLabel,
                ForeColor = TextMuted,
                Text = title,
                TextAlign = ContentAlignment.MiddleLeft
            };
            card.Controls.Add(valueLabel);
            card.Controls.Add(titleLabel);
            return card;
        }

        // ==================================================================
        // Data
        // ==================================================================

        private void RefreshDashboard()
        {
            if (!dbReady)
            {
                return;
            }

            fillingDashboard = true;
            try
            {
                var summaries = repo.GetClientSummaries();
                dashItems = repo.GetDashboardItems();
                var open = OrdersInView();

                lblKpiTotal.Text = summaries.Sum(s => s.Total).ToString();
                lblKpiOpen.Text = summaries.Sum(s => s.Open).ToString();
                lblKpiDone.Text = summaries.Sum(s => s.Completed).ToString();
                lblKpiPending.Text = dashItems.Count(x => !x.IsDone).ToString();

                clientBars.SetData(summaries);

                // the open orders; keep the chosen one selected if it is still open
                dgvOpen.Rows.Clear();
                foreach (var order in open)
                {
                    int percent = order.ItemCount == 0 ? 0 : (int)Math.Round(100.0 * order.CompletedCount / order.ItemCount);
                    int index = dgvOpen.Rows.Add(order.ClientName, order.FileName, FormatDate(order.ReceivedOn),
                        order.CompletedCount + " / " + order.ItemCount, percent + "%");
                    dgvOpen.Rows[index].Tag = order;
                }
                dgvOpen.ClearSelection();
                if (pendingFilterPoId.HasValue)
                {
                    bool found = false;
                    foreach (DataGridViewRow row in dgvOpen.Rows)
                    {
                        var order = (PoOpenOrderRow)row.Tag;
                        if (order.PoId == pendingFilterPoId.Value)
                        {
                            row.Selected = true;
                            found = true;
                            break;
                        }
                    }
                    if (!found)
                    {
                        pendingFilterPoId = null;
                    }
                }
            }
            catch (Exception ex)
            {
                ShowError("The dashboard could not be loaded:\n\n" + ex.Message);
            }
            finally
            {
                fillingDashboard = false;
            }
            FillPending();
        }

        private void OpenOrderSelected()
        {
            if (fillingDashboard || dgvOpen.SelectedRows.Count == 0)
            {
                return;
            }
            var order = dgvOpen.SelectedRows[0].Tag as PoOpenOrderRow;
            if (order != null)
            {
                pendingFilterPoId = order.PoId;
                FillPending();
            }
        }

        private void OpenOrderDoubleClicked(int rowIndex)
        {
            if (rowIndex < 0)
            {
                return;
            }
            var order = dgvOpen.Rows[rowIndex].Tag as PoOpenOrderRow;
            if (order == null)
            {
                return;
            }
            ShowPage(false);
            SelectPath(order.FilePath);
        }

        // The words typed in the search box must all be in the item code / description of the item.
        private bool Matches(PoDashItem x)
        {
            if (tbDashSearch == null) return true;
            var words = tbDashSearch.Text.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0) return true;
            string text = (x.ItemLabel ?? "") + " " + (x.SearchText ?? "");
            return words.All(w => text.IndexOf(w, StringComparison.CurrentCultureIgnoreCase) >= 0);
        }

        private bool InView(PoDashItem x)
        {
            return dashView == 0 ? x.HasOpen : dashView == 1 ? x.HasDispatched : x.HasInvoiced;
        }

        // The orders that have at least one item in the shown view. An order with items in several stages is in several views.
        // Items are counted once each (the parts an item was split into when it was invoiced in parts are added up).
        private List<PoOpenOrderRow> OrdersInView()
        {
            var rows = new List<PoOpenOrderRow>();
            foreach (var po in dashItems.GroupBy(x => x.PoId))
            {
                if (!po.Any(x => InView(x) && Matches(x)))
                {
                    continue;
                }
                var first = po.First();
                rows.Add(new PoOpenOrderRow
                {
                    PoId = first.PoId,
                    ClientName = first.ClientName,
                    FileName = first.FileName,
                    FilePath = first.FilePath,
                    ReceivedOn = first.ReceivedOn,
                    ItemCount = po.Count(),
                    CompletedCount = po.Count(x => x.IsDone)
                });
            }
            return rows.OrderBy(r => r.ReceivedOn, StringComparer.Ordinal).ThenBy(r => r.PoId).ToList();
        }

        private void ChangeView(int step)
        {
            dashView = (dashView + step + 3) % 3;
            pendingFilterPoId = null;
            RefreshDashboard();
        }

        // The items of the shown view, of all orders or of the one chosen in the list.
        private void FillPending()
        {
            if (!dbReady)
            {
                return;
            }
            try
            {
                var items = dashItems.Where(x => InView(x) && Matches(x) && (!pendingFilterPoId.HasValue || x.PoId == pendingFilterPoId.Value)).ToList();
                dgvPending.Rows.Clear();
                foreach (var item in items)
                {
                    int index = dgvPending.Rows.Add(item.ClientName, item.FileName, item.ItemLabel, FormatQty(item.Ordered),
                        FormatQty(item.Completed), FormatQty(item.Invoiced), FormatQty(item.Dispatched), FormatQty(item.Pending),
                        string.Join(", ", item.Statuses));
                    dgvPending.Rows[index].Tag = item;
                }
                lblPendingTitle.Text = dashView == 0 ? "Open items - not started or in progress"
                                     : dashView == 1 ? "Dispatched items - waiting for the invoice"
                                     : "Invoiced items - waiting for the payment";
                lblOrdersTitle.Text = dashView == 0 ? "Open purchase orders"
                                    : dashView == 1 ? "Purchase orders with dispatched items"
                                    : "Purchase orders with invoiced items";

                if (pendingFilterPoId.HasValue)
                {
                    var name = items.Count > 0 ? items[0].FileName : "this order";
                    lblPendingFilter.Text = "  Showing " + name + " only - " + items.Count + (items.Count == 1 ? " item" : " items");
                }
                else
                {
                    lblPendingFilter.Text = "  Showing all orders - " + items.Count + (items.Count == 1 ? " item" : " items");
                }
                btnShowAllPending.Visible = pendingFilterPoId.HasValue;
            }
            catch (Exception ex)
            {
                ShowError("The pending items could not be loaded:\n\n" + ex.Message);
            }
        }

        // ==================================================================
        // Bars: purchase orders per client
        // ==================================================================

        // A bar for every client: the orders that are still open (coral) and the completed ones (blue).
        private class ClientBars : Control
        {
            private const int RowHeight = 34;
            private const int TopSpace = 30;
            private readonly PurchaseOrderView owner;
            private List<PoClientSummary> data = new List<PoClientSummary>();

            public ClientBars(PurchaseOrderView owner)
            {
                this.owner = owner;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = Color.White;
            }

            public void SetData(List<PoClientSummary> summaries)
            {
                data = summaries;
                Height = Math.Max(80, TopSpace + data.Count * RowHeight + 8);
                Invalidate();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.Clear(Color.White);

                // legend
                DrawLegend(g, 0, "Open", Coral);
                DrawLegend(g, 70, "Completed", BlueColor);

                if (data.Count == 0)
                {
                    TextRenderer.DrawText(g, "No purchase orders yet.", owner.fontBase, new Point(0, TopSpace + 6), TextMuted);
                    return;
                }

                int labelWidth = Math.Min(150, Width / 3);
                int barLeft = labelWidth + 8;
                int textWidth = 112;
                int maxBar = Math.Max(40, Width - barLeft - textWidth - 8);
                int largest = data.Max(d => d.Total);

                int y = TopSpace;
                foreach (var summary in data)
                {
                    TextRenderer.DrawText(g, summary.ClientName, owner.fontBase, new Rectangle(0, y, labelWidth, RowHeight - 6), TextDark,
                        TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);

                    int total = (int)Math.Round((double)maxBar * summary.Total / largest);
                    int openWidth = summary.Total == 0 ? 0 : (int)Math.Round((double)total * summary.Open / summary.Total);
                    int doneWidth = total - openWidth;
                    using (var coral = new SolidBrush(Coral))
                    using (var blue = new SolidBrush(BlueColor))
                    {
                        g.FillRectangle(coral, barLeft, y + 6, openWidth, RowHeight - 16);
                        g.FillRectangle(blue, barLeft + openWidth, y + 6, doneWidth, RowHeight - 16);
                    }
                    TextRenderer.DrawText(g, summary.Total + " received, " + summary.Open + " open", owner.fontBase,
                        new Rectangle(barLeft + total + 8, y, textWidth, RowHeight - 6), TextMuted,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                    y += RowHeight;
                }
            }

            private void DrawLegend(Graphics g, int x, string text, Color color)
            {
                using (var brush = new SolidBrush(color))
                {
                    g.FillRectangle(brush, x, 8, 12, 12);
                }
                TextRenderer.DrawText(g, text, owner.fontLabel, new Point(x + 16, 5), TextMuted, TextFormatFlags.NoPadding);
            }
        }
    }
}
