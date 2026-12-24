using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Lists the dispatched items of a client's purchase orders that are not invoiced yet.
    // The same item (same code, description and unit price) in several orders is shown once, with the quantities added up.
    public class InvoicePickDialog : Form
    {
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color RowLine = ColorTranslator.FromHtml("#EAF0F4");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        private readonly List<InvoiceLine> groups = new List<InvoiceLine>();
        private DataGridView grid;
        private CheckBox chkAll;

        // The rows ticked by the user, ready to be put into the invoice.
        public List<InvoiceLine> Selected { get; private set; }

        public InvoicePickDialog(string clientName, List<AvailablePoItem> items)
        {
            Selected = new List<InvoiceLine>();
            Text = "Dispatched items - " + clientName;
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(980, 560);
            MinimumSize = new Size(760, 380);
            BackColor = AppBack;
            Font = new Font("Segoe UI", 9F);
            ShowInTaskbar = false;

            BuildGroups(items);
            BuildUi();
            FillGrid();
        }

        private static string Normal(string s)
        {
            return Regex.Replace((s ?? "").ToLowerInvariant(), @"\s+", " ").Trim();
        }

        private void BuildGroups(List<AvailablePoItem> items)
        {
            var map = new Dictionary<string, InvoiceLine>();
            foreach (var item in items)
            {
                string key = Normal(item.ItemCode) + "|" + Normal(item.Description) + "|" +
                             item.UnitPrice.ToString("0.####", CultureInfo.InvariantCulture);
                InvoiceLine line;
                if (!map.TryGetValue(key, out line))
                {
                    line = new InvoiceLine
                    {
                        ItemCode = item.ItemCode,
                        Description = item.Description,
                        Hsn = item.Hsn,
                        UnitPrice = item.UnitPrice
                    };
                    map[key] = line;
                    groups.Add(line);
                }
                line.Qty += item.Qty;
                line.MaxQty += item.Qty;
                line.Sources.Add(new InvoiceSource { PoItemId = item.PoItemId, PoId = item.PoId, PoName = item.PoName, Qty = item.Qty });
                if (line.Hsn.Length == 0) line.Hsn = item.Hsn;
            }
            foreach (var g in groups)
            {
                g.OrderNos = PoNumberText.Combine(g.Sources.Select(s => s.PoName));
            }
        }

        private void BuildUi()
        {
            var note = new Label
            {
                Dock = DockStyle.Top,
                Height = 46,
                Padding = new Padding(14, 12, 14, 0),
                ForeColor = TextMuted,
                Text = "Only dispatched items that are not invoiced yet are listed. The same item in several orders is shown once with the quantities added. " +
                       "Tick the items for this invoice."
            };

            grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = RowLine,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 34,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            };
            grid.ColumnHeadersDefaultCellStyle.BackColor = BlueTint;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = BlueColor;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9F);
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = BlueTint;
            grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = BlueColor;
            grid.DefaultCellStyle.ForeColor = TextDark;
            grid.DefaultCellStyle.SelectionBackColor = BlueTint;
            grid.DefaultCellStyle.SelectionForeColor = TextDark;
            grid.DefaultCellStyle.Padding = new Padding(3, 4, 3, 4);
            grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;

            grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "colTick", HeaderText = "", Width = 34 });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "colCode", HeaderText = "Item code", Width = 120, ReadOnly = true });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDesc", HeaderText = "Description", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, ReadOnly = true });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "colOrders", HeaderText = "Purchase orders", Width = 190, ReadOnly = true });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "colQty", HeaderText = "Dispatched qty", Width = 100, ReadOnly = true });
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPrice", HeaderText = "Unit price", Width = 90, ReadOnly = true });
            foreach (var name in new[] { "colQty", "colPrice" })
            {
                grid.Columns[name].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            }
            grid.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.CellClick += (s, e) =>
            {
                // a click anywhere on the row ticks it
                if (e.RowIndex >= 0 && e.ColumnIndex != 0)
                {
                    var cell = grid.Rows[e.RowIndex].Cells[0];
                    cell.Value = !(cell.Value is bool && (bool)cell.Value);
                }
            };

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 54, BackColor = AppBack, Padding = new Padding(14, 9, 14, 9) };
            chkAll = new CheckBox { Text = "Select all", AutoSize = true, Left = 14, Top = 17, ForeColor = TextDark };
            chkAll.CheckedChanged += (s, e) =>
            {
                foreach (DataGridViewRow row in grid.Rows) row.Cells[0].Value = chkAll.Checked;
            };
            var ok = MakeButton("Add selected items", true);
            var cancel = MakeButton("Cancel", false);
            ok.Dock = DockStyle.Right;
            cancel.Dock = DockStyle.Right;
            ok.Width = 170;
            cancel.Width = 100;
            ok.Click += (s, e) => Accept();
            cancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };
            var gap = new Panel { Dock = DockStyle.Right, Width = 8 };
            bottom.Controls.Add(chkAll);
            bottom.Controls.Add(ok);
            bottom.Controls.Add(gap);
            bottom.Controls.Add(cancel);
            chkAll.BringToFront();

            Controls.Add(grid);
            Controls.Add(note);
            Controls.Add(bottom);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private Button MakeButton(string text, bool primary)
        {
            var b = new Button
            {
                Text = text,
                Height = 36,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI Semibold", 9.5F),
                Cursor = Cursors.Hand,
                BackColor = primary ? Coral : Color.White,
                ForeColor = primary ? Color.White : BlueColor
            };
            b.FlatAppearance.BorderColor = primary ? Coral : CardBorder;
            b.FlatAppearance.MouseOverBackColor = primary ? CoralDark : BlueTint;
            return b;
        }

        private void FillGrid()
        {
            foreach (var g in groups)
            {
                int i = grid.Rows.Add(false, g.ItemCode, g.Description, g.OrderNos,
                    PoFields.FormatQty(g.Qty), g.UnitPrice.ToString("0.00", CultureInfo.InvariantCulture));
                grid.Rows[i].Tag = g;
            }
            if (groups.Count == 0)
            {
                grid.Visible = false;
                var empty = new Label
                {
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleCenter,
                    ForeColor = TextMuted,
                    Text = "This client has no dispatched items waiting for an invoice.\nSet the items to Dispatched in the Purchase Order tab first."
                };
                Controls.Add(empty);
                empty.BringToFront();       // a fill control must be laid out last
            }
        }

        private void Accept()
        {
            Selected = new List<InvoiceLine>();
            foreach (DataGridViewRow row in grid.Rows)
            {
                if (row.Cells[0].Value is bool && (bool)row.Cells[0].Value)
                {
                    Selected.Add((InvoiceLine)row.Tag);
                }
            }
            if (Selected.Count == 0)
            {
                MessageBox.Show(this, "Tick at least one item.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}