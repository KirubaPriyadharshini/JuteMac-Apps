using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Invoice" page.
    //   New Invoice - client and header details, items picked from dispatched purchase order items (same items of several
    //                 orders are added up) or typed by hand, everything editable. "Generate" saves the invoice and makes
    //                 the invoice and delivery challan (Excel) and the packing list (Word) in C:\JuteMac\Invoice\<number>.
    //   Invoices    - the invoices made so far; the PDF files are made here, on request.
    public class InvoiceView : UserControl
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
        private static readonly Color LockedBack = ColorTranslator.FromHtml("#EDF1F5");
        private static readonly Color Success = ColorTranslator.FromHtml("#2E8B57");

        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontCardTitle = new Font("Segoe UI Semibold", 11F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);

        private readonly InvoiceRepository repo = new InvoiceRepository();
        private readonly ToolTip tips = new ToolTip();
        private List<Party> clients = new List<Party>();
        private readonly List<InvoiceLine> lines = new List<InvoiceLine>();
        private bool dbReady;
        private bool loading;
        private bool orderNosEdited;
        private int lastClientIndex = -1;

        private Panel pageHost, newPage, listPage;
        private Button btnTabNew, btnTabList;

        // new invoice
        private ComboBox cbClient;
        private TextBox tbInvoiceNo, tbDcNo, tbOrders, tbPacking, tbTransporter, tbLr, tbVehicle, tbPermit, tbIgst, tbCourier, tbFinal;
        private DateTimePicker dtpDate;
        private TextBox tbFinYear;
        private DataGridView dgv;
        private Label lblTotals, lblWords;
        private Button btnAddFromPo, btnAddBlank, btnRemove, btnCombine, btnDiscount, btnGenerate, btnClear;
        private bool finalEdited, settingFinal;
        private long editingId;                 // 0 = a new invoice; otherwise the invoice that is being changed
        private Invoice editingInv;
        private Label lblEditBanner;

        // invoices
        private DataGridView dgvInvoices;
        private Button btnRefresh;
        private ContextMenuStrip invoiceMenu;
        private ComboBox cbListYear;
        private bool listYearLoading;
        private Label lblListNote;

        public InvoiceView()
        {
            Dock = DockStyle.Fill;
            BackColor = AppBack;
            Font = fontBase;
            DoubleBuffered = true;

            pageHost = new Panel { Dock = DockStyle.Fill, BackColor = AppBack, Padding = new Padding(0, 10, 0, 0) };
            newPage = BuildNewPage();
            listPage = BuildListPage();
            pageHost.Controls.Add(newPage);
            pageHost.Controls.Add(listPage);

            Controls.Add(pageHost);
            Controls.Add(BuildTabBar());
            ShowPage(true);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                tips.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible && !DesignMode)
            {
                LoadAll();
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

                loading = true;
                string keep = SelectedClient() == null ? null : SelectedClient().Code;
                cbClient.Items.Clear();
                foreach (var c in clients) cbClient.Items.Add(c.Name);
                if (keep != null)
                {
                    int i = clients.FindIndex(c => c.Code == keep);
                    cbClient.SelectedIndex = i;
                }
                lastClientIndex = cbClient.SelectedIndex;
                loading = false;

                ShowNextNumbers();
                LoadInvoices();
            }
            catch (Exception ex)
            {
                loading = false;
                MessageBox.Show(this, "The invoice data could not be opened:\n\n" + ex.Message + "\n\nDatabase file: " + SpareListRepository.DbPath,
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private Party SelectedClient()
        {
            int i = cbClient == null ? -1 : cbClient.SelectedIndex;
            return i >= 0 && i < clients.Count ? clients[i] : null;
        }

        private void ShowNextNumbers()
        {
            if (editingId != 0) return;
            // the next number, until the user types another one
            if (tbInvoiceNo.Tag == null || tbInvoiceNo.Text.Trim().Length == 0)
            {
                bool before = loading;
                loading = true;
                string next = repo.NextInvoiceNo(FinancialYear.Of(dtpDate.Value.Date)).ToString("D3", CultureInfo.InvariantCulture);
                tbInvoiceNo.Text = next;
                tbDcNo.Text = next;
                tbInvoiceNo.Tag = null;
                loading = before;
            }
        }

        // ==================================================================
        // Tabs
        // ==================================================================

        private Control BuildTabBar()
        {
            var bar = new Panel { Dock = DockStyle.Top, Height = 44, BackColor = AppBack };
            btnTabNew = NewTab("New Invoice", 0);
            btnTabList = NewTab("Invoices", 130);
            btnTabNew.Click += (s, e) => ShowPage(true);
            btnTabList.Click += (s, e) => { ShowPage(false); if (dbReady) LoadInvoices(); };
            bar.Controls.Add(btnTabNew);
            bar.Controls.Add(btnTabList);
            return bar;
        }

        private Button NewTab(string text, int left)
        {
            var b = new Button
            {
                Text = text,
                Left = left,
                Top = 4,
                Width = 126,
                Height = 36,
                FlatStyle = FlatStyle.Flat,
                Font = fontButton,
                Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderSize = 0;
            return b;
        }

        private void MarkTab(Button b, bool active)
        {
            b.BackColor = active ? BlueColor : Color.White;
            b.ForeColor = active ? Color.White : BlueColor;
            b.FlatAppearance.MouseOverBackColor = active ? BlueColor : BlueTint;
        }

        private void ShowPage(bool newInvoice)
        {
            newPage.Visible = newInvoice;
            listPage.Visible = !newInvoice;
            MarkTab(btnTabNew, newInvoice);
            MarkTab(btnTabList, !newInvoice);
        }

        // ==================================================================
        // Small builders
        // ==================================================================

        private Button MakeButton(string text, bool primary, int width)
        {
            var b = new Button
            {
                Text = text,
                Width = width,
                Height = 34,
                FlatStyle = FlatStyle.Flat,
                Font = fontButton,
                Cursor = Cursors.Hand,
                BackColor = primary ? Coral : Color.White,
                ForeColor = primary ? Color.White : BlueColor,
                Margin = new Padding(0, 0, 8, 0)
            };
            b.FlatAppearance.BorderColor = primary ? Coral : CardBorder;
            b.FlatAppearance.MouseOverBackColor = primary ? CoralDark : BlueTint;
            return b;
        }

        private Control Field(string label, Control input, int width)
        {
            var panel = new Panel { Width = width, Height = 58, Margin = new Padding(0, 0, 14, 6) };
            var lbl = new Label { Text = label, Dock = DockStyle.Top, Height = 20, Font = fontLabel, ForeColor = TextMuted };
            input.Dock = DockStyle.Top;
            if (input is TextBox) ((TextBox)input).Font = fontInput;
            if (input is ComboBox) ((ComboBox)input).Font = fontInput;
            if (input is DateTimePicker) ((DateTimePicker)input).Font = fontInput;
            panel.Controls.Add(input);
            panel.Controls.Add(lbl);
            return panel;
        }

        private TextBox Box()
        {
            return new TextBox { BorderStyle = BorderStyle.FixedSingle };
        }

        private Panel Card()
        {
            var card = new Panel { BackColor = Color.White, Padding = new Padding(16, 12, 16, 12) };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            return card;
        }

        private void StyleGrid(DataGridView g)
        {
            g.AllowUserToAddRows = false;
            g.AllowUserToDeleteRows = false;
            g.AllowUserToResizeRows = false;
            g.RowHeadersVisible = true;
            g.RowHeadersWidth = 22;
            g.BackgroundColor = Color.White;
            g.BorderStyle = BorderStyle.None;
            g.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            g.GridColor = RowLine;
            g.EnableHeadersVisualStyles = false;
            g.ColumnHeadersHeight = 34;
            g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            g.ColumnHeadersDefaultCellStyle.BackColor = BlueTint;
            g.ColumnHeadersDefaultCellStyle.ForeColor = BlueColor;
            g.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9F);
            g.ColumnHeadersDefaultCellStyle.SelectionBackColor = BlueTint;
            g.ColumnHeadersDefaultCellStyle.SelectionForeColor = BlueColor;
            g.DefaultCellStyle.ForeColor = TextDark;
            g.DefaultCellStyle.SelectionBackColor = BlueTint;
            g.DefaultCellStyle.SelectionForeColor = TextDark;
            g.DefaultCellStyle.Padding = new Padding(3, 4, 3, 4);
            g.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            g.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
            g.RowHeadersDefaultCellStyle.BackColor = BlueTint;
            g.RowHeadersDefaultCellStyle.SelectionBackColor = BlueTint;
        }

        // ==================================================================
        // New invoice page
        // ==================================================================

        private Panel BuildNewPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = AppBack };

            // ---- details card
            var details = Card();
            details.Dock = DockStyle.Top;
            details.Height = 290;
            var title = new Label { Text = "Invoice details", Dock = DockStyle.Top, Height = 28, Font = fontCardTitle, ForeColor = TextDark };
            lblEditBanner = new Label { Dock = DockStyle.Top, Height = 24, ForeColor = CoralDark, Font = fontLabel, Visible = false };
            var flow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, AutoScroll = false };

            cbClient = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            cbClient.SelectedIndexChanged += ClientChanged;
            tbInvoiceNo = Box();
            // the invoice number can be changed; the DC number is always the same
            tbInvoiceNo.TextChanged += (s, e) =>
            {
                if (loading) return;
                tbInvoiceNo.Tag = "edited";
                tbDcNo.Text = tbInvoiceNo.Text.Trim();
            };
            tbDcNo = Box();
            tbDcNo.ReadOnly = true;
            tbDcNo.BackColor = LockedBack;
            dtpDate = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd-MM-yyyy" };
            tbFinYear = Box();
            tbFinYear.ReadOnly = true;
            tbFinYear.BackColor = LockedBack;
            tbFinYear.Text = FinancialYear.Of(dtpDate.Value.Date);
            // another date can be in another financial year, where the numbers start again: the number follows the date
            dtpDate.ValueChanged += (s, e) =>
            {
                tbFinYear.Text = FinancialYear.Of(dtpDate.Value.Date);
                if (!loading && dbReady) ShowNextNumbers();
            };
            tbOrders = Box();
            tbOrders.TextChanged += (s, e) => { if (!loading) orderNosEdited = true; };
            tbPacking = Box();
            tbTransporter = Box();
            tbLr = Box();
            tbVehicle = Box();
            tbPermit = Box();
            tbIgst = Box();
            tbIgst.Text = "18";
            tbIgst.TextChanged += (s, e) => UpdateTotals();
            tbCourier = Box();
            tbCourier.TextChanged += (s, e) => UpdateTotals();
            tips.SetToolTip(tbCourier, "Courier charges: added after the GST (no GST on it) and included in the final total.");

            flow.Controls.Add(Field("Client *", cbClient, 300));
            flow.Controls.Add(Field("Invoice no", tbInvoiceNo, 90));
            flow.Controls.Add(Field("DC no (same)", tbDcNo, 90));
            flow.Controls.Add(Field("Invoice date", dtpDate, 130));
            flow.Controls.Add(Field("Financial year", tbFinYear, 90));
            flow.Controls.Add(Field("IGST %", tbIgst, 70));
            flow.Controls.Add(Field("Order numbers (Order Ref)", tbOrders, 300));
            flow.Controls.Add(Field("Packing details (e.g. 5 Wooden case)", tbPacking, 260));
            flow.Controls.Add(Field("Transporter name", tbTransporter, 240));
            flow.Controls.Add(Field("L.R. No & date", tbLr, 240));
            flow.Controls.Add(Field("Vehicle no", tbVehicle, 160));
            flow.Controls.Add(Field("Road permit no", tbPermit, 160));
            details.Controls.Add(flow);
            details.Controls.Add(lblEditBanner);
            details.Controls.Add(title);

            // ---- items card
            var items = Card();
            items.Dock = DockStyle.Fill;
            var itemsTitle = new Label { Text = "Items", Dock = DockStyle.Top, Height = 28, Font = fontCardTitle, ForeColor = TextDark };

            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, WrapContents = false };
            btnAddFromPo = MakeButton("Add from purchase orders...", true, 210);
            btnAddBlank = MakeButton("Add a line by hand", false, 150);
            btnRemove = MakeButton("Remove selected lines", false, 170);
            btnCombine = MakeButton("Combine selected lines", false, 180);
            btnCombine.Click += (s, e) => CombineSelectedLines();
            btnDiscount = MakeButton("Discount % for lines...", false, 190);
            btnDiscount.Click += (s, e) => ApplyDiscount();
            tips.SetToolTip(btnDiscount, "Sets the discount % of the selected lines (all lines when none is selected). It is taken off the unit price; the invoice shows the rate after the discount.");
            tips.SetToolTip(btnCombine, "Select two or more lines (click the row numbers with Ctrl) that are the same item with slightly different descriptions, and make them one line.");
            btnAddFromPo.Click += (s, e) => AddFromPurchaseOrders();
            btnAddBlank.Click += (s, e) => AddBlankLine();
            btnRemove.Click += (s, e) => RemoveSelectedLines();
            toolbar.Controls.Add(btnAddFromPo);
            toolbar.Controls.Add(btnAddBlank);
            toolbar.Controls.Add(btnRemove);
            toolbar.Controls.Add(btnCombine);
            toolbar.Controls.Add(btnDiscount);

            dgv = new DataGridView { Dock = DockStyle.Fill, SelectionMode = DataGridViewSelectionMode.RowHeaderSelect };
            StyleGrid(dgv);
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colNo", HeaderText = "S.No.", Width = 50, ReadOnly = true });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colCode", HeaderText = "Item code", Width = 110 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDesc", HeaderText = "Description", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colHsn", HeaderText = "HSN code", Width = 90 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colQty", HeaderText = "Quantity", Width = 80 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPrice", HeaderText = "Unit price", Width = 90 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDisc", HeaderText = "Discount %", Width = 80 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colNet", HeaderText = "Unit price after discount", Width = 100, ReadOnly = true });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colAmount", HeaderText = "Amount", Width = 100, ReadOnly = true });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colCase", HeaderText = "Case no.", Width = 70 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { Name = "colOrders", HeaderText = "Orders", Width = 150 });
            foreach (var name in new[] { "colQty", "colPrice", "colDisc", "colNet", "colAmount" })
            {
                dgv.Columns[name].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            }
            dgv.Columns["colAmount"].DefaultCellStyle.BackColor = LockedBack;
            dgv.Columns["colNo"].DefaultCellStyle.BackColor = LockedBack;
            dgv.CellEndEdit += GridCellEndEdit;
            tips.SetToolTip(dgv, "Every cell can be edited. In the description press Ctrl+Enter for a new line.");

            var totals = new Panel { Dock = DockStyle.Bottom, Height = 98 };
            var finalRow = new Panel { Dock = DockStyle.Top, Height = 32 };
            tbFinal = new TextBox { Dock = DockStyle.Right, Width = 130, Font = fontInput, TextAlign = HorizontalAlignment.Right };
            tbFinal.TextChanged += (s, e) =>
            {
                if (loading || settingFinal) return;
                finalEdited = tbFinal.Text.Trim().Length > 0;
                UpdateTotals(true);
            };
            tips.SetToolTip(tbFinal, "The final total. It follows the items; type another amount to round it off (clear the box to go back to the calculated total).");
            var courierLabel = new Label { Dock = DockStyle.Right, Width = 110, Text = "Courier charges", ForeColor = TextDark, Font = fontLabel, TextAlign = ContentAlignment.MiddleRight };
            tbCourier.Dock = DockStyle.Right;
            tbCourier.Width = 100;
            tbCourier.Font = fontInput;
            tbCourier.TextAlign = HorizontalAlignment.Right;
            var finalLabel = new Label { Dock = DockStyle.Right, Width = 250, Text = "Final total (editable, for rounding)", ForeColor = TextDark, Font = fontLabel, TextAlign = ContentAlignment.MiddleRight };
            finalRow.Controls.Add(courierLabel);
            finalRow.Controls.Add(tbCourier);
            finalRow.Controls.Add(finalLabel);
            finalRow.Controls.Add(tbFinal);
            lblTotals = new Label { Dock = DockStyle.Top, Height = 28, Font = new Font("Segoe UI Semibold", 10F), ForeColor = TextDark, TextAlign = ContentAlignment.MiddleRight };
            lblWords = new Label { Dock = DockStyle.Top, Height = 24, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleRight };
            totals.Controls.Add(lblWords);
            totals.Controls.Add(finalRow);
            totals.Controls.Add(lblTotals);

            items.Controls.Add(dgv);
            items.Controls.Add(totals);
            items.Controls.Add(toolbar);
            items.Controls.Add(itemsTitle);

            // ---- buttons
            var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 52, Padding = new Padding(0, 10, 0, 0), WrapContents = false };
            btnGenerate = MakeButton("Generate invoice, DC and packing list", true, 290);
            btnClear = MakeButton("Clear", false, 90);
            btnGenerate.Click += (s, e) => Generate();
            btnClear.Click += (s, e) => { if (editingId != 0) CancelEdit(); else ClearForm(true); };
            actions.Controls.Add(btnGenerate);
            actions.Controls.Add(btnClear);

            var spacer = new Panel { Dock = DockStyle.Top, Height = 10 };

            page.Controls.Add(items);
            page.Controls.Add(actions);
            page.Controls.Add(spacer);
            page.Controls.Add(details);
            RefreshGrid();
            return page;
        }

        // ---- the grid and the lines ------------------------------------------------

        private void RefreshGrid()
        {
            dgv.Rows.Clear();
            foreach (var line in lines)
            {
                int i = dgv.Rows.Add();
                dgv.Rows[i].Tag = line;
                WriteRow(dgv.Rows[i], line, i + 1);
            }
            UpdateTotals();
        }

        private static string Num(double v) { return PoFields.FormatQty(v); }

        private void WriteRow(DataGridViewRow row, InvoiceLine line, int no)
        {
            row.Cells["colNo"].Value = no.ToString(CultureInfo.InvariantCulture);
            row.Cells["colCode"].Value = line.ItemCode;
            row.Cells["colDesc"].Value = line.Description;
            row.Cells["colHsn"].Value = line.Hsn;
            row.Cells["colQty"].Value = Num(line.Qty);
            row.Cells["colPrice"].Value = line.UnitPrice.ToString("0.00", CultureInfo.InvariantCulture);
            row.Cells["colDisc"].Value = line.DiscountPercent == 0 ? "" : line.DiscountPercent.ToString("0.##", CultureInfo.InvariantCulture);
            row.Cells["colNet"].Value = line.NetPrice.ToString("0.00", CultureInfo.InvariantCulture);
            row.Cells["colAmount"].Value = line.Amount.ToString("#,##0.00", CultureInfo.InvariantCulture);
            row.Cells["colCase"].Value = line.CaseNo;
            row.Cells["colOrders"].Value = line.OrderNos;
        }

        private static bool TryNumber(object value, out double number)
        {
            var text = Convert.ToString(value) ?? "";
            return double.TryParse(text.Replace(",", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out number);
        }

        private void GridCellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var row = dgv.Rows[e.RowIndex];
            var line = row.Tag as InvoiceLine;
            if (line == null) return;

            string col = dgv.Columns[e.ColumnIndex].Name;
            var value = row.Cells[e.ColumnIndex].Value;
            string text = Convert.ToString(value) ?? "";
            double number;
            switch (col)
            {
                case "colCode": line.ItemCode = text.Trim(); break;
                case "colDesc": line.Description = text.Trim(); break;
                case "colHsn": line.Hsn = text.Trim(); break;
                case "colOrders": line.OrderNos = text.Trim(); break;
                case "colCase": line.CaseNo = text.Trim(); break;
                case "colQty":
                    if (!TryNumber(value, out number) || number <= 0)
                    {
                        MessageBox.Show(this, "The quantity must be a number greater than zero.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else if (line.MaxQty > 0 && number > line.MaxQty + 1e-9)
                    {
                        MessageBox.Show(this, "Only " + Num(line.MaxQty) + " is dispatched for this item, so more cannot be invoiced.",
                            "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        line.Qty = number;
                    }
                    break;
                case "colDisc":
                    if (text.Trim().Length == 0)
                    {
                        line.DiscountPercent = 0;
                    }
                    else if (!TryNumber(value, out number) || number < 0 || number > 100)
                    {
                        MessageBox.Show(this, "The discount must be a percentage between 0 and 100.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        line.DiscountPercent = number;
                    }
                    break;
                case "colPrice":
                    if (!TryNumber(value, out number) || number < 0)
                    {
                        MessageBox.Show(this, "The unit price must be a number.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        line.UnitPrice = number;
                    }
                    break;
            }
            WriteRow(row, line, e.RowIndex + 1);
            UpdateTotals();
            if (col == "colOrders") SyncOrderNos();
        }

        private static string Money(double v) { return v.ToString("#,##0.00", CultureInfo.InvariantCulture); }

        // Subtotal, tax, courier, the total before rounding and the final total (typed or calculated).
        private void CurrentTotals(out double sub, out double tax, out double courier, out double before, out double total)
        {
            double igst;
            if (!TryNumber(tbIgst == null ? "18" : tbIgst.Text, out igst)) igst = 0;
            if (tbCourier == null || tbCourier.Text.Trim().Length == 0 || !TryNumber(tbCourier.Text, out courier)) courier = 0;
            sub = lines.Sum(l => l.Amount);
            tax = Math.Round(sub * igst / 100.0, 2);
            before = Math.Round(sub + tax + courier, 2);
            total = before;
            double typed;
            if (finalEdited && tbFinal != null && TryNumber(tbFinal.Text, out typed)) total = Math.Round(typed, 2);
        }

        private void UpdateTotals() { UpdateTotals(false); }

        private void UpdateTotals(bool fromFinalBox)
        {
            if (lblTotals == null) return;
            if (!fromFinalBox) finalEdited = false;       // the items or the tax changed: the total is calculated again
            double igst;
            if (!TryNumber(tbIgst == null ? "18" : tbIgst.Text, out igst)) igst = 0;
            double sub, tax, courier, before, total;
            CurrentTotals(out sub, out tax, out courier, out before, out total);
            if (!finalEdited && tbFinal != null)
            {
                settingFinal = true;
                tbFinal.Text = lines.Count == 0 ? "" : before.ToString("0.00", CultureInfo.InvariantCulture);
                settingFinal = false;
            }
            string text = "Subtotal " + Money(sub) +
                          "     IGST @" + igst.ToString("0.##", CultureInfo.InvariantCulture) + "%  " + Money(tax);
            if (courier != 0) text += "     Courier " + Money(courier);
            double round = Math.Round(total - before, 2);
            if (round != 0) text += "     Round off " + Money(round);
            lblTotals.Text = text + "     Grand total " + Money(total);
            lblWords.Text = lines.Count == 0 ? "" : NumberWords.Rupees(total);
        }

        // The order numbers of the header follow the items, until the user types there.
        private void SyncOrderNos()
        {
            if (orderNosEdited) return;
            // picked items know their purchase orders; typed rows are read from their text.
            // Several numbers are written the short way: HO/2627/001,002
            var names = lines.SelectMany(l => l.Sources.Count > 0
                                ? l.Sources.Select(s => s.PoName)
                                : (l.OrderNos ?? "").Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries));
            loading = true;
            tbOrders.Text = PoNumberText.Combine(names);
            loading = false;
        }

        private static string LineKey(InvoiceLine l)
        {
            return (l.ItemCode ?? "").Trim().ToLowerInvariant() + "|" +
                   System.Text.RegularExpressions.Regex.Replace((l.Description ?? "").ToLowerInvariant(), @"\s+", " ").Trim() + "|" +
                   l.UnitPrice.ToString("0.####", CultureInfo.InvariantCulture);
        }

        // ---- buttons ---------------------------------------------------------------

        private void ClientChanged(object sender, EventArgs e)
        {
            if (loading) return;
            if (lines.Any(l => l.Sources.Count > 0))
            {
                var answer = MessageBox.Show(this,
                    "The items picked from purchase orders belong to the previous client. Remove them from the invoice?",
                    "Invoice", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer == DialogResult.No)
                {
                    loading = true;
                    cbClient.SelectedIndex = lastClientIndex;
                    loading = false;
                    return;
                }
                lines.RemoveAll(l => l.Sources.Count > 0);
                RefreshGrid();
                SyncOrderNos();
            }
            lastClientIndex = cbClient.SelectedIndex;
        }

        private void AddFromPurchaseOrders()
        {
            var client = SelectedClient();
            if (client == null)
            {
                MessageBox.Show(this, "Select the client first.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                cbClient.Focus();
                return;
            }
            try
            {
                var inInvoice = new HashSet<long>(lines.SelectMany(l => l.Sources).Select(s => s.PoItemId));
                var available = repo.GetAvailableItems(client.Code).Where(a => !inInvoice.Contains(a.PoItemId)).ToList();
                using (var dialog = new InvoicePickDialog(client.Name, available))
                {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    foreach (var picked in dialog.Selected)
                    {
                        var same = lines.FirstOrDefault(l => l.Sources.Count > 0 && LineKey(l) == LineKey(picked));
                        if (same != null)
                        {
                            // the same item again (another order): club it into the row that is there
                            same.Qty += picked.Qty;
                            same.MaxQty += picked.MaxQty;
                            same.Sources.AddRange(picked.Sources);
                            same.OrderNos = PoNumberText.Combine(same.Sources.Select(s => s.PoName));
                        }
                        else
                        {
                            lines.Add(picked);
                        }
                    }
                }
                RefreshGrid();
                SyncOrderNos();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The purchase order items could not be read:\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void AddBlankLine()
        {
            lines.Add(new InvoiceLine { Qty = 1 });
            RefreshGrid();
            int last = dgv.Rows.Count - 1;
            dgv.CurrentCell = dgv.Rows[last].Cells["colDesc"];
            dgv.BeginEdit(true);
        }

        private void RemoveSelectedLines()
        {
            var rows = dgv.SelectedRows.Cast<DataGridViewRow>().ToList();
            if (rows.Count == 0 && dgv.CurrentRow != null) rows.Add(dgv.CurrentRow);
            if (rows.Count == 0) return;
            foreach (var row in rows)
            {
                var line = row.Tag as InvoiceLine;
                if (line != null) lines.Remove(line);
            }
            RefreshGrid();
            SyncOrderNos();
        }

        // One discount % for the selected lines, or for all lines when none is selected.
        private void ApplyDiscount()
        {
            dgv.EndEdit();
            var targets = dgv.SelectedRows.Cast<DataGridViewRow>().Select(r => r.Tag as InvoiceLine).Where(l => l != null).ToList();
            if (targets.Count == 0) targets = lines.ToList();
            if (targets.Count == 0)
            {
                MessageBox.Show(this, "There are no lines yet.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            double percent;
            using (var dialog = new Form())
            {
                dialog.Text = "Discount";
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.ClientSize = new Size(360, 130);
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.Font = fontBase;
                dialog.Controls.Add(new Label { Text = "Discount % for " + targets.Count + (targets.Count == 1 ? " line" : " lines") + " (0 removes it):", Left = 14, Top = 14, Width = 330 });
                var box = new TextBox { Left = 14, Top = 42, Width = 100, TextAlign = HorizontalAlignment.Right };
                dialog.Controls.Add(box);
                var ok = new Button { Text = "Apply", Left = 170, Top = 86, Width = 80, Height = 30, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 260, Top = 86, Width = 80, Height = 30, DialogResult = DialogResult.Cancel };
                dialog.Controls.Add(ok);
                dialog.Controls.Add(cancel);
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                if (!TryNumber(box.Text, out percent) || percent < 0 || percent > 100)
                {
                    MessageBox.Show(this, "The discount must be a percentage between 0 and 100.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            foreach (var l in targets) l.DiscountPercent = percent;
            RefreshGrid();
        }

        // Two or more lines of the same item (the descriptions differ a little between purchase orders) become one line:
        // the quantities are added, and the description, code, HSN and unit price of the line that is chosen are kept.
        private void CombineSelectedLines()
        {
            dgv.EndEdit();
            var picked = dgv.SelectedRows.Cast<DataGridViewRow>().OrderBy(r => r.Index).Select(r => r.Tag as InvoiceLine).Where(l => l != null).ToList();
            if (picked.Count < 2)
            {
                MessageBox.Show(this, "Select two or more lines first (click the row numbers at the left, with Ctrl for several).", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int keep = 0;
            using (var dialog = new Form())
            {
                dialog.Text = "Combine lines";
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.ClientSize = new Size(760, 120 + picked.Count * 26);
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.Font = fontBase;
                dialog.Controls.Add(new Label { Text = "Which line should the combined line look like? Its description, code, HSN and unit price are kept; the quantities are added.", Left = 14, Top = 12, Width = 730, Height = 34 });
                var radios = new List<RadioButton>();
                int y = 50;
                for (int i = 0; i < picked.Count; i++)
                {
                    var l = picked[i];
                    var rb = new RadioButton
                    {
                        Left = 20,
                        Top = y,
                        Width = 720,
                        Checked = i == 0,
                        AutoEllipsis = true,
                        Text = (string.IsNullOrWhiteSpace(l.ItemCode) ? "" : l.ItemCode + " - ") + l.Description + "   |   qty " + Num(l.Qty) + "   |   price " + l.UnitPrice.ToString("0.00", CultureInfo.InvariantCulture)
                    };
                    radios.Add(rb);
                    dialog.Controls.Add(rb);
                    y += 26;
                }
                var ok = new Button { Text = "Combine", Left = 560, Top = y + 12, Width = 90, Height = 30, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 660, Top = y + 12, Width = 84, Height = 30, DialogResult = DialogResult.Cancel };
                dialog.Controls.Add(ok);
                dialog.Controls.Add(cancel);
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;
                dialog.ClientSize = new Size(760, y + 56);
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                keep = Math.Max(0, radios.FindIndex(r => r.Checked));
            }

            var target = picked[keep];
            foreach (var other in picked)
            {
                if (other == target) continue;
                target.Qty += other.Qty;
                target.MaxQty += other.MaxQty;
                target.Sources.AddRange(other.Sources);
                lines.Remove(other);
            }
            target.OrderNos = PoNumberText.Combine(target.Sources.Count > 0
                ? target.Sources.Select(x => x.PoName)
                : picked.SelectMany(p => (p.OrderNos ?? "").Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)));
            RefreshGrid();
            SyncOrderNos();
        }

        private void ClearForm(bool ask)
        {
            if (ask && (lines.Count > 0))
            {
                if (MessageBox.Show(this, "Clear the items and the details of this invoice?", "Invoice",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            }
            loading = true;
            lines.Clear();
            orderNosEdited = false;
            tbOrders.Text = "";
            tbPacking.Text = "";
            tbTransporter.Text = "";
            tbLr.Text = "";
            tbVehicle.Text = "";
            tbPermit.Text = "";
            tbCourier.Text = "";
            finalEdited = false;
            tbInvoiceNo.Tag = null;
            tbInvoiceNo.Text = "";
            tbDcNo.Text = "";
            dtpDate.Value = DateTime.Today;
            loading = false;
            RefreshGrid();
            if (dbReady) ShowNextNumbers();
        }

        // ---- generate -------------------------------------------------------------

        // Checks the form and builds the invoice from it; null (after a message) when something is wrong.
        private Invoice BuildInvoice(Party client)
        {
            dgv.EndEdit();
            var good = lines.Where(l => l.Qty > 0 && (l.Description ?? "").Trim().Length > 0).ToList();
            if (good.Count == 0 || good.Count != lines.Count)
            {
                MessageBox.Show(this, good.Count == 0
                    ? "Add at least one item."
                    : "Every item needs a description and a quantity.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return null;
            }
            double igst;
            if (!TryNumber(tbIgst.Text, out igst) || igst < 0 || igst > 100)
            {
                MessageBox.Show(this, "IGST % must be a number between 0 and 100.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbIgst.Focus();
                return null;
            }
            double courier = 0;
            if (tbCourier.Text.Trim().Length > 0 && (!TryNumber(tbCourier.Text, out courier) || courier < 0))
            {
                MessageBox.Show(this, "Courier charges must be an amount (0 or more), or empty.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbCourier.Focus();
                return null;
            }
            double typedFinal;
            if (finalEdited && (!TryNumber(tbFinal.Text, out typedFinal) || typedFinal <= 0))
            {
                MessageBox.Show(this, "The final total must be an amount.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbFinal.Focus();
                return null;
            }
            double invoiceNumber;
            if (!TryNumber(tbInvoiceNo.Text, out invoiceNumber) || invoiceNumber < 1 || invoiceNumber > 999999 || invoiceNumber != Math.Floor(invoiceNumber))
            {
                MessageBox.Show(this, "The invoice number must be a whole number such as 007.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbInvoiceNo.Focus();
                return null;
            }
            // more than one package (a number above 1 in the packing details): every item should say which case it is in
            bool manyPackages = System.Text.RegularExpressions.Regex.Matches(tbPacking.Text ?? "", @"\d+")
                .Cast<System.Text.RegularExpressions.Match>()
                .Any(m => m.Value.Length > 9 || long.Parse(m.Value, CultureInfo.InvariantCulture) > 1);
            int noCase = good.Count(l => (l.CaseNo ?? "").Trim().Length == 0);
            if (manyPackages && noCase > 0)
            {
                var answer = MessageBox.Show(this,
                    "The packing details (" + tbPacking.Text.Trim() + ") show more than one package, but " + noCase + " of " + good.Count +
                    " item(s) have no Case no.\n\nWithout case numbers the packing list cannot be split case-wise.\n\nYes - go back and add the case numbers.\nNo - continue without them.",
                    "Case no.", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer == DialogResult.Yes)
                {
                    dgv.Focus();
                    return null;
                }
            }
            double sub, tax, c, before, total;
            CurrentTotals(out sub, out tax, out c, out before, out total);
            return new Invoice
            {
                InvoiceNo = (int)invoiceNumber,
                DcNo = (int)invoiceNumber,
                ClientCode = client.Code,
                ClientName = client.Name,
                InvoiceDate = dtpDate.Value.Date,
                FinYear = FinancialYear.Of(dtpDate.Value.Date),
                OrderNos = tbOrders.Text.Trim(),
                PackingDetails = tbPacking.Text.Trim(),
                TransporterName = tbTransporter.Text.Trim(),
                LrNo = tbLr.Text.Trim(),
                VehicleNo = tbVehicle.Text.Trim(),
                PermitNo = tbPermit.Text.Trim(),
                IgstPercent = igst,
                CourierCharges = courier,
                RoundOff = Math.Round(total - before, 2),
                Lines = good
            };
        }

        private void Generate()
        {
            if (editingId != 0) { SaveEdit(); return; }
            var client = SelectedClient();
            if (client == null)
            {
                MessageBox.Show(this, "Select the client.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                cbClient.Focus();
                return;
            }
            var inv = BuildInvoice(client);
            if (inv == null) return;
            if (repo.NumberInUse(inv.InvoiceNo, inv.FinYear))
            {
                MessageBox.Show(this, "Invoice (and DC) number " + inv.InvoiceNo.ToString("D3", CultureInfo.InvariantCulture) + "/" + inv.FinYear + " is already used. Type another number.",
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbInvoiceNo.Focus();
                return;
            }
            var missing = InvoiceFiles.MissingTemplates();
            if (missing.Count > 0)
            {
                MessageBox.Show(this, "These template files were not found:\n\n" + string.Join("\n", missing) +
                    "\n\nPut the three templates in " + InvoiceFiles.RootFolder + " and try again.",
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Cursor = Cursors.WaitCursor;
            btnGenerate.Enabled = false;
            string folder;
            try
            {
                // the files first: when they fail nothing is saved and nothing in the purchase orders changes
                folder = InvoiceFiles.Generate(inv, client);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                btnGenerate.Enabled = true;
                MessageBox.Show(this, "The files could not be made (Microsoft Excel must be installed, and the files must not be open):\n\n" + ex.Message,
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                repo.Create(inv);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                btnGenerate.Enabled = true;
                MessageBox.Show(this, "The invoice could not be saved:\n\n" + ex.Message +
                    "\n\n(The files in " + folder + " were made but the purchase orders were not changed.)",
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Cursor = Cursors.Default;
            btnGenerate.Enabled = true;

            string message = "Invoice " + inv.InvoiceRefText + " is ready.\n\nThe invoice, delivery challan and packing list are in:\n" + folder +
                             "\n\nYou can edit them if you like. Use the Invoices tab to make the PDF files.";
            message += "\n\nThe invoiced items are marked 'Invoice Generated' in the purchase orders. They become Completed when the payment is received (Invoices tab, Payment received).";
            MessageBox.Show(this, message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ClearForm(false);
            LoadInvoices();
        }

        // ---- change an invoice -------------------------------------------------------

        private void StartEdit()
        {
            var row = SelectedInvoice();
            if (row == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (row.IsRecord)
            {
                MessageBox.Show(this, "This is an old invoice that was only recorded (it has no items here), so there is nothing to change.\nYou can delete it and record it again with the right details.",
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (editingId == 0 && lines.Count > 0 &&
                MessageBox.Show(this, "The New Invoice page has items that are not saved. Replace them with the invoice to change?", "Invoice",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            Invoice inv;
            try
            {
                inv = repo.GetInvoice(row.Id);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The invoice could not be read:\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (inv == null) return;

            editingId = inv.Id;
            editingInv = inv;
            loading = true;
            int ci = clients.FindIndex(c => c.Code == inv.ClientCode);
            cbClient.SelectedIndex = ci;
            lastClientIndex = ci;
            cbClient.Enabled = false;
            tbInvoiceNo.Text = inv.InvoiceNo.ToString("D3", CultureInfo.InvariantCulture);
            tbInvoiceNo.Tag = null;
            tbInvoiceNo.ReadOnly = true;
            tbInvoiceNo.BackColor = LockedBack;
            tbDcNo.Text = inv.DcNo.ToString("D3", CultureInfo.InvariantCulture);
            tbFinYear.Text = inv.FinYear;
            // the date can change inside the financial year only (the number belongs to the year)
            int start = 2000 + int.Parse(FinancialYear.Yy1(inv.FinYear), CultureInfo.InvariantCulture);
            dtpDate.MinDate = DateTimePicker.MinimumDateTime;
            dtpDate.MaxDate = DateTimePicker.MaximumDateTime;
            dtpDate.Value = inv.InvoiceDate;
            dtpDate.MinDate = new DateTime(start, 4, 1);
            dtpDate.MaxDate = new DateTime(start + 1, 3, 31);
            tbOrders.Text = inv.OrderNos;
            orderNosEdited = true;
            tbPacking.Text = inv.PackingDetails;
            tbTransporter.Text = inv.TransporterName;
            tbLr.Text = inv.LrNo;
            tbVehicle.Text = inv.VehicleNo;
            tbPermit.Text = inv.PermitNo;
            tbIgst.Text = inv.IgstPercent.ToString("0.##", CultureInfo.InvariantCulture);
            tbCourier.Text = inv.CourierCharges == 0 ? "" : inv.CourierCharges.ToString("0.00", CultureInfo.InvariantCulture);
            lines.Clear();
            lines.AddRange(inv.Lines);
            loading = false;
            RefreshGrid();
            if (inv.RoundOff != 0)
            {
                finalEdited = true;
                settingFinal = true;
                tbFinal.Text = inv.Total.ToString("0.00", CultureInfo.InvariantCulture);
                settingFinal = false;
                UpdateTotals(true);
            }
            lblEditBanner.Text = "Changing invoice " + inv.InvoiceRefText + " - the number, client and year stay. Items taken out, or fewer pieces, go back to the purchase orders when you save (add them again after that).";
            lblEditBanner.Visible = true;
            btnGenerate.Text = "Update invoice";
            btnClear.Text = "Cancel";
            tips.SetToolTip(btnAddFromPo, "Add more items from the client's purchase orders. Items that you removed from this invoice are available again after you save the change.");
            ShowPage(true);
        }

        private void LeaveEditMode()
        {
            editingId = 0;
            editingInv = null;
            cbClient.Enabled = true;
            tbInvoiceNo.ReadOnly = false;
            tbInvoiceNo.BackColor = Color.White;
            dtpDate.MinDate = DateTimePicker.MinimumDateTime;
            dtpDate.MaxDate = DateTimePicker.MaximumDateTime;
            lblEditBanner.Visible = false;
            btnGenerate.Text = "Generate invoice, DC and packing list";
            btnClear.Text = "Clear";
        }

        private void CancelEdit()
        {
            LeaveEditMode();
            ClearForm(false);
            ShowPage(false);
        }

        private void SaveEdit()
        {
            var client = SelectedClient();
            if (client == null || editingInv == null) return;
            var inv = BuildInvoice(client);
            if (inv == null) return;
            inv.Id = editingInv.Id;
            inv.InvoiceNo = editingInv.InvoiceNo;
            inv.DcNo = editingInv.DcNo;
            inv.FinYear = editingInv.FinYear;
            inv.Folder = editingInv.Folder;

            var answer = MessageBox.Show(this,
                "Make the invoice, delivery challan and packing list files again from these details?\n\n" +
                "Yes - the Excel / Word files in the folder are replaced (changes that you made by hand in them are lost; signed PDFs are kept).\n" +
                "No - only the saved data and the purchase orders are changed; the files stay as they are.",
                "Invoice " + inv.InvoiceRefText, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) return;
            bool regenerate = answer == DialogResult.Yes;
            if (regenerate)
            {
                var missing = InvoiceFiles.MissingTemplates();
                if (missing.Count > 0)
                {
                    MessageBox.Show(this, "These template files were not found:\n\n" + string.Join("\n", missing), "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            Cursor = Cursors.WaitCursor;
            btnGenerate.Enabled = false;
            try
            {
                repo.Update(inv);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                btnGenerate.Enabled = true;
                MessageBox.Show(this, "The invoice could not be changed (nothing was saved):\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string note = "";
            if (regenerate)
            {
                try
                {
                    InvoiceFiles.Generate(inv, client);
                }
                catch (Exception ex)
                {
                    note = "\n\nThe data is saved, but the files could not be made again (Microsoft Excel must be installed, and the files must not be open):\n" + ex.Message +
                           "\nChange the invoice again and save it to make the files.";
                }
            }
            Cursor = Cursors.Default;
            btnGenerate.Enabled = true;
            MessageBox.Show(this, "Invoice " + inv.InvoiceRefText + " is changed and the purchase orders are updated." + note, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            LeaveEditMode();
            ClearForm(false);
            LoadInvoices();
            ShowPage(false);
        }

        private void DeleteSelected()
        {
            var row = SelectedInvoice();
            if (row == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (row.Paid > 0.005)
            {
                MessageBox.Show(this, "Payments are recorded for this invoice. Delete the payments first (Payment received...), then delete the invoice.",
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            bool hasFolder = !string.IsNullOrEmpty(row.Folder) && Directory.Exists(row.Folder);
            string question = "Delete invoice " + row.InvoiceRefText + " (" + row.ClientName + ")?\n\nIts items go back to the purchase orders as dispatched, ready to be invoiced again.";
            if (hasFolder) question += "\n\nYes - delete the invoice and its folder with all the files.\nNo - delete the invoice but keep the folder and files.";
            var answer = hasFolder
                ? MessageBox.Show(this, question, "Delete invoice", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning)
                : MessageBox.Show(this, question, "Delete invoice", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) == DialogResult.OK ? DialogResult.No : DialogResult.Cancel;
            if (answer == DialogResult.Cancel) return;
            try
            {
                repo.DeleteInvoice(row.Id);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string note = "";
            if (hasFolder && answer == DialogResult.Yes)
            {
                try { Directory.Delete(row.Folder, true); }
                catch (Exception ex) { note = "\n\nThe folder could not be deleted (delete it yourself):\n" + ex.Message; }
            }
            MessageBox.Show(this, "Invoice " + row.InvoiceRefText + " is deleted." + note, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            if (editingId == row.Id) CancelEdit();
            LoadInvoices();
            if (editingId == 0) ShowNextNumbers();
        }

        // ==================================================================
        // Invoices page
        // ==================================================================

        private Panel BuildListPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = AppBack, Visible = false };
            var card = Card();
            card.Dock = DockStyle.Fill;
            var title = new Label { Text = "Invoices made", Dock = DockStyle.Top, Height = 28, Font = fontCardTitle, ForeColor = TextDark };

            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, WrapContents = false };
            btnRefresh = MakeButton("Refresh", false, 90);
            btnRefresh.Click += (s, e) => LoadInvoices();
            cbListYear = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90, Font = fontInput, Margin = new Padding(0, 6, 12, 0) };
            cbListYear.SelectedIndexChanged += (s, e) => { if (!listYearLoading) LoadInvoices(); };
            var yearLabel = new Label { Text = "Financial year", AutoSize = true, Margin = new Padding(0, 11, 6, 0), ForeColor = TextMuted };
            toolbar.Controls.Add(yearLabel);
            toolbar.Controls.Add(cbListYear);
            toolbar.Controls.Add(btnRefresh);

            // click an invoice to get the menu of what can be done with it
            invoiceMenu = new ContextMenuStrip { Font = fontBase, ShowImageMargin = false };
            invoiceMenu.Items.Add("Convert to PDF", null, (s, e) => ConvertSelected()).ToolTipText = "Makes a PDF of the invoice, the delivery challan and the packing list, as they are in the folder now.";
            invoiceMenu.Items.Add("Open folder", null, (s, e) => OpenSelectedFolder());
            invoiceMenu.Items.Add(new ToolStripSeparator());
            invoiceMenu.Items.Add("Upload documents...", null, (s, e) => UploadDocuments()).ToolTipText = "Upload the signed invoice, DC and packing list, the e-way slip and the LR (several files each). Works for old invoices too.";
            invoiceMenu.Items.Add("Zip dispatch documents", null, (s, e) => ZipDispatchDocuments()).ToolTipText = "Puts the uploaded files in Dispatch Documents_<invoice no>.zip in the invoice folder.";
            invoiceMenu.Items.Add(new ToolStripSeparator());
            invoiceMenu.Items.Add("Payment received...", null, (s, e) => MarkPayment()).ToolTipText = "Record a payment received for the invoice. When it is fully paid its items become Completed.";
            invoiceMenu.Items.Add(new ToolStripSeparator());
            invoiceMenu.Items.Add("Change invoice...", null, (s, e) => StartEdit()).ToolTipText = "Change the items, quantities, prices, courier charges or details. The purchase orders are updated to match.";
            invoiceMenu.Items.Add("Delete invoice", null, (s, e) => DeleteSelected()).ToolTipText = "Delete the invoice. Its items go back to the purchase orders. Not possible while payments are recorded.";

            lblListNote = new Label { Dock = DockStyle.Bottom, Height = 26, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };

            dgvInvoices = new DataGridView { Dock = DockStyle.Fill, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, ReadOnly = true };
            StyleGrid(dgvInvoices);
            dgvInvoices.RowHeadersVisible = false;
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colInv", HeaderText = "Invoice", Width = 100 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDc", HeaderText = "DC", Width = 100 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDate", HeaderText = "Date", Width = 100 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colClient", HeaderText = "Client", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colOrders", HeaderText = "Orders", Width = 220 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colTotal", HeaderText = "Grand total", Width = 120 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPaid", HeaderText = "Received", Width = 100 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colBalance", HeaderText = "Balance", Width = 100 });
            dgvInvoices.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDocs", HeaderText = "Signed / E-way / LR", Width = 230 });
            dgvInvoices.Columns["colTotal"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            dgvInvoices.Columns["colPaid"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            dgvInvoices.Columns["colBalance"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            // a double left-click opens the folder; a right-click gives the menu
            dgvInvoices.CellDoubleClick += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                SelectInvoiceRow(e.RowIndex, e.ColumnIndex);
                OpenSelectedFolder();
            };
            dgvInvoices.CellMouseClick += (s, e) =>
            {
                if (e.RowIndex < 0 || e.Button != MouseButtons.Right) return;
                SelectInvoiceRow(e.RowIndex, e.ColumnIndex);
                invoiceMenu.Show(Cursor.Position);
            };

            card.Controls.Add(dgvInvoices);
            card.Controls.Add(lblListNote);
            card.Controls.Add(toolbar);
            card.Controls.Add(title);
            page.Controls.Add(card);
            return page;
        }

        private void LoadInvoices()
        {
            try
            {
                dgvInvoices.Rows.Clear();
                FillYearList();
                string year = cbListYear.SelectedItem as string;
                bool all = year == null || year == AllYears;
                foreach (var row in repo.GetInvoices())
                {
                    if (!all && row.FinYear != year) continue;
                    string date = row.InvoiceDate;
                    DateTime d;
                    if (DateTime.TryParseExact(date, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                    {
                        date = d.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture);
                    }
                    int i = dgvInvoices.Rows.Add(row.InvoiceRefText, row.DcRefText, date, row.ClientName, row.OrderNos,
                        row.Total.ToString("#,##0.00", CultureInfo.InvariantCulture),
                        row.Paid.ToString("#,##0.00", CultureInfo.InvariantCulture),
                        row.Balance.ToString("#,##0.00", CultureInfo.InvariantCulture), DocumentsText(row));
                    dgvInvoices.Rows[i].Tag = row;
                    dgvInvoices.Rows[i].Cells["colBalance"].Style.ForeColor = row.Balance <= 0.005 ? Success : CoralDark;
                }
                lblListNote.Text = dgvInvoices.Rows.Count == 0 ? "No invoice in this financial year." : "Right-click an invoice for the menu; double-click opens its folder.  " +
                    dgvInvoices.Rows.Count + " invoice(s)" + (all ? "" : " in " + year) + ".";
            }
            catch (Exception ex)
            {
                lblListNote.Text = "The invoices could not be read: " + ex.Message;
            }
        }

        private void SelectInvoiceRow(int rowIndex, int columnIndex)
        {
            dgvInvoices.ClearSelection();
            dgvInvoices.Rows[rowIndex].Selected = true;
            dgvInvoices.CurrentCell = dgvInvoices.Rows[rowIndex].Cells[Math.Max(0, columnIndex)];
        }

        private const string AllYears = "All";

        // The financial years in the dropdown; the current year is chosen the first time.
        private void FillYearList()
        {
            var years = repo.GetFinYears();
            bool first = cbListYear.Items.Count == 0;
            string keep = cbListYear.SelectedItem as string;
            listYearLoading = true;
            cbListYear.Items.Clear();
            foreach (var y in years) cbListYear.Items.Add(y);
            cbListYear.Items.Add(AllYears);
            string pick = first ? FinancialYear.Of(DateTime.Today) : keep;
            int i = pick == null ? -1 : cbListYear.Items.IndexOf(pick);
            cbListYear.SelectedIndex = i >= 0 ? i : 0;
            listYearLoading = false;
        }

        private static string DocumentsText(InvoiceListRow row)
        {
            string folder = row.Folder;
            Func<bool, string> yes = ok => ok ? "yes" : "-";
            return "Signed inv " + yes(InvoiceFiles.IsSigned(folder, InvoiceFiles.SignedInvoice, row.InvoiceNoText)) +
                   " DC " + yes(InvoiceFiles.IsSigned(folder, InvoiceFiles.SignedDc, row.DcNoText)) +
                   " PL " + yes(InvoiceFiles.IsSigned(folder, InvoiceFiles.SignedPacking, row.InvoiceNoText)) +
                   "  E-way " + yes(InvoiceFiles.FindDocument(folder, InvoiceFiles.EwayName) != null) +
                   "  LR " + yes(InvoiceFiles.FindDocument(folder, InvoiceFiles.LrName) != null);
        }

        // The upload form: signed invoice, DC and packing list, e-way slip and LR, for a made or an old invoice.
        private void UploadDocuments()
        {
            var inv = SelectedInvoice();
            try
            {
                using (var dialog = new InvoiceDocsDialog(repo, clients, inv == null ? "" : inv.InvoiceNoText, inv == null ? "" : inv.FinYear))
                {
                    dialog.ShowDialog(this);
                    if (dialog.Saved) LoadInvoices();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The form could not be opened:\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Payment received for the selected invoice.
        private void MarkPayment()
        {
            var inv = SelectedInvoice();
            if (inv == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                using (var dialog = new InvoicePaymentDialog(repo, inv))
                {
                    dialog.ShowDialog(this);
                    if (dialog.Changed) LoadInvoices();
                    if (dialog.FinishedPos.Count > 0)
                    {
                        MessageBox.Show(this, "All items of " + dialog.FinishedPos.Count + " purchase order(s) are now completed. Open them in the Purchase Order tab to move them to the Completed folder.",
                            "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The payment form could not be opened:\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Zips the uploaded signed documents, e-way slip and LR of the selected invoice.
        private void ZipDispatchDocuments()
        {
            var inv = SelectedInvoice();
            if (inv == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                int count;
                Cursor = Cursors.WaitCursor;
                string zip = InvoiceFiles.ZipDispatch(inv.Folder, inv.InvoiceNoText, inv.DcNoText, out count);
                Cursor = Cursors.Default;
                if (zip == null)
                {
                    MessageBox.Show(this, "No documents have been uploaded for this invoice yet (use Upload documents...).", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (MessageBox.Show(this, count + " file(s) are zipped in:\n" + zip + "\n\nOpen the folder?", "Invoice",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                {
                    Process.Start(new ProcessStartInfo { FileName = "explorer.exe", Arguments = "/select,\"" + zip + "\"", UseShellExecute = true });
                }
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                MessageBox.Show(this, "The zip file could not be made (is a file open?):\n\n" + ex.Message, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private InvoiceListRow SelectedInvoice()
        {
            if (dgvInvoices.CurrentRow == null) return null;
            return dgvInvoices.CurrentRow.Tag as InvoiceListRow;
        }

        private void OpenSelectedFolder()
        {
            var inv = SelectedInvoice();
            if (inv == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!Directory.Exists(inv.Folder))
            {
                MessageBox.Show(this, "The folder was not found:\n" + inv.Folder, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Process.Start(new ProcessStartInfo { FileName = inv.Folder, UseShellExecute = true });
        }

        private void ConvertSelected()
        {
            var inv = SelectedInvoice();
            if (inv == null)
            {
                MessageBox.Show(this, "Select an invoice.", "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!Directory.Exists(inv.Folder))
            {
                MessageBox.Show(this, "The folder was not found:\n" + inv.Folder, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Cursor = Cursors.WaitCursor;
            try
            {
                var made = InvoiceFiles.ConvertToPdf(inv.Folder);
                Cursor = Cursors.Default;
                MessageBox.Show(this, made.Count + " PDF file(s) made in:\n" + inv.Folder, "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                MessageBox.Show(this, "The PDF files could not be made (Microsoft Excel and Word must be installed, and the files must not be open):\n\n" + ex.Message,
                    "Invoice", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }
    }
}