using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Expense Tracker" page: money received (green, +) and money spent (red, -).
    // The filters sit under the column headings of the grid, like in Excel. The balance at the bottom is the
    // balance of the rows that are shown (the selected dates and the other filters).
    public class ExpenseView : UserControl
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
        private static readonly Color Green = ColorTranslator.FromHtml("#1E8E3E");
        private static readonly Color Red = ColorTranslator.FromHtml("#D93025");

        private const string AllParties = "";
        private const int HeaderTextHeight = 30;
        private const int FilterHeight = 28;

        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);
        private readonly Font fontAmount = new Font("Segoe UI Semibold", 10F);

        private readonly ExpenseRepository repo = new ExpenseRepository();
        private List<ExpenseEntry> shown = new List<ExpenseEntry>();
        private Dictionary<long, int> serials = new Dictionary<long, int>();
        private bool dbReady;
        private bool loading;

        private DataGridView dgv;
        private ComboBox cbDate, cbParty, cbMode;
        private TextBox tbSl, tbBill, tbDesc, tbRefF, tbAmountF;
        private DateTimePicker dtpFrom, dtpTo;
        private Panel rangePanel;
        private Button btnAdd, btnEdit, btnDelete, btnClear, btnReset;

        // the entry form above the buttons (adds a new transaction, or changes the one picked in the grid)
        private DateTimePicker dtpEntryDate;
        private TextBox tbEntryBill, tbEntryParty, tbEntryDesc, tbEntryRef, tbEntryAmount;
        private ComboBox cbEntryMode;
        private Label lblEntryRef;
        private RadioButton rbSpent, rbIncome;
        private long editingId;
        private bool rebuilding;
        private Label lblIncome, lblSpent, lblBalance, lblCount, lblPeriod, lblFinalBalance;
        private readonly Timer typingTimer = new Timer { Interval = 300 };

        public ExpenseView()
        {
            Dock = DockStyle.Fill;
            BackColor = AppBack;
            Font = fontBase;
            DoubleBuffered = true;

            var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 10, 0, 0), BackColor = AppBack };
            var card = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(1) };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            BuildGrid();
            card.Controls.Add(dgv);
            card.Controls.Add(BuildBalanceBar());
            body.Controls.Add(card);

            Controls.Add(body);
            Controls.Add(BuildToolbar());
            Controls.Add(BuildEntryCard());
            ResetForm();

            typingTimer.Tick += (s, e) => { typingTimer.Stop(); Reload(); };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                typingTimer.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible && !DesignMode)
            {
                try
                {
                    if (!dbReady)
                    {
                        repo.EnsureDatabase();
                        dbReady = true;
                    }
                    RefreshPartyFilter();
                    Reload();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "The expense data could not be opened:\n\n" + ex.Message + "\n\nDatabase file: " + SpareListRepository.DbPath,
                        "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        // ==================================================================
        // Layout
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
                Margin = new Padding(0, 0, 8, 0),
                UseVisualStyleBackColor = false
            };
            b.FlatAppearance.BorderColor = primary ? Coral : CardBorder;
            b.FlatAppearance.MouseOverBackColor = primary ? CoralDark : BlueTint;
            return b;
        }

        private Control EntryField(string label, Control input, int width, out Label caption)
        {
            var panel = new Panel { Width = width, Height = 54, Margin = new Padding(0, 0, 12, 4) };
            caption = new Label { Text = label, Dock = DockStyle.Top, Height = 20, ForeColor = TextMuted, Font = new Font("Segoe UI Semibold", 8.5F) };
            input.Dock = DockStyle.Top;
            input.Font = new Font("Segoe UI", 10F);
            panel.Controls.Add(input);
            panel.Controls.Add(caption);
            return panel;
        }

        private Control BuildEntryCard()
        {
            var card = new Panel { Dock = DockStyle.Top, BackColor = Color.White, Padding = new Padding(14, 8, 14, 4), AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            var flow = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true };

            dtpEntryDate = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd-MM-yyyy" };
            tbEntryBill = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbEntryParty = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbEntryDesc = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            cbEntryMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            cbEntryMode.Items.AddRange(ExpenseRepository.PayModes);
            cbEntryMode.SelectedIndexChanged += (s, e) => EntryModeChanged();
            tbEntryRef = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbEntryAmount = new TextBox { BorderStyle = BorderStyle.FixedSingle, TextAlign = HorizontalAlignment.Right };

            Label unused;
            flow.Controls.Add(EntryField("Date", dtpEntryDate, 120, out unused));
            flow.Controls.Add(EntryField("Bill No.", tbEntryBill, 120, out unused));
            flow.Controls.Add(EntryField("Party Name *", tbEntryParty, 210, out unused));
            flow.Controls.Add(EntryField("Description", tbEntryDesc, 250, out unused));
            flow.Controls.Add(EntryField("Payment Mode", cbEntryMode, 110, out unused));
            flow.Controls.Add(EntryField("Id", tbEntryRef, 170, out lblEntryRef));

            var typePanel = new Panel { Width = 250, Height = 54, Margin = new Padding(0, 0, 12, 4) };
            var typeCaption = new Label { Text = "Type", Dock = DockStyle.Top, Height = 20, ForeColor = TextMuted, Font = new Font("Segoe UI Semibold", 8.5F) };
            rbSpent = new RadioButton { Text = "Spent (-)", AutoSize = true, Checked = true, Location = new Point(0, 24), ForeColor = Red };
            rbIncome = new RadioButton { Text = "Income (+)", AutoSize = true, Location = new Point(100, 24), ForeColor = Green };
            typePanel.Controls.Add(rbSpent);
            typePanel.Controls.Add(rbIncome);
            typePanel.Controls.Add(typeCaption);
            flow.Controls.Add(typePanel);

            flow.Controls.Add(EntryField("Amount *", tbEntryAmount, 130, out unused));

            card.Controls.Add(flow);
            return card;
        }

        private void EntryModeChanged()
        {
            string mode = cbEntryMode.SelectedItem as string;
            bool needsId = mode == ExpenseRepository.Cheque || mode == ExpenseRepository.Upi||mode==ExpenseRepository.BankTransfer;
            lblEntryRef.Text = mode == ExpenseRepository.Cheque ? "Cheque No. *" : mode == ExpenseRepository.Upi || mode == ExpenseRepository.BankTransfer ? "Transaction ID *" : "Id (not for cash)";
            tbEntryRef.Enabled = needsId;
            if (!needsId)
            {
                tbEntryRef.Text = "";
            }
        }

        // Empty form for a new transaction.
        private void ResetForm()
        {
            editingId = 0;
            dtpEntryDate.Value = DateTime.Today;
            tbEntryBill.Text = "";
            tbEntryParty.Text = "";
            tbEntryDesc.Text = "";
            cbEntryMode.SelectedIndex = 0;
            tbEntryRef.Text = "";
            rbSpent.Checked = true;
            tbEntryAmount.Text = "";
            EntryModeChanged();
            SetEditButtons();
        }

        private void FillForm(ExpenseEntry e)
        {
            editingId = e.Id;
            dtpEntryDate.Value = e.EntryDate < dtpEntryDate.MinDate ? DateTime.Today : e.EntryDate;
            tbEntryBill.Text = e.BillNo;
            tbEntryParty.Text = e.PartyName;
            tbEntryDesc.Text = e.Description;
            cbEntryMode.SelectedItem = e.PayMode;
            if (cbEntryMode.SelectedIndex < 0) cbEntryMode.SelectedIndex = 0;
            EntryModeChanged();
            tbEntryRef.Text = e.RefId;
            rbIncome.Checked = e.IsIncome;
            rbSpent.Checked = !e.IsIncome;
            tbEntryAmount.Text = e.Amount.ToString("0.##", CultureInfo.InvariantCulture);
            SetEditButtons();
        }

        private void SetEditButtons()
        {
            btnEdit.Enabled = editingId > 0;
            btnDelete.Enabled = editingId > 0;
        }

        // The transaction typed in the form, or null (with a message) when something is missing.
        private ExpenseEntry ReadForm()
        {
            string party = tbEntryParty.Text.Trim();
            if (party.Length == 0)
            {
                Warn("Enter the party name.");
                tbEntryParty.Focus();
                return null;
            }
            string mode = (cbEntryMode.SelectedItem as string) ?? ExpenseRepository.Cash;
            if (mode != ExpenseRepository.Cash && tbEntryRef.Text.Trim().Length == 0)
            {
                Warn(mode == ExpenseRepository.Cheque ? "Enter the cheque number." : "Enter the transaction id.");
                tbEntryRef.Focus();
                return null;
            }
            double amount;
            if (!double.TryParse(tbEntryAmount.Text.Replace(",", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out amount) || amount <= 0)
            {
                Warn("Enter the amount as a number greater than zero.");
                tbEntryAmount.Focus();
                return null;
            }
            return new ExpenseEntry
            {
                Id = editingId,
                EntryDate = dtpEntryDate.Value.Date,
                BillNo = tbEntryBill.Text.Trim(),
                PartyName = party,
                Description = tbEntryDesc.Text.Trim(),
                PayMode = mode,
                RefId = tbEntryRef.Text.Trim(),
                IsIncome = rbIncome.Checked,
                Amount = Math.Round(amount, 2)
            };
        }

        private void Warn(string text)
        {
            MessageBox.Show(this, text, "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private Control BuildToolbar()
        {
            var wrap = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = AppBack };
            lblFinalBalance = new Label
            {
                Dock = DockStyle.Right,
                Width = 360,
                TextAlign = ContentAlignment.MiddleRight,
                Font = new Font("Segoe UI Semibold", 11F),
                Padding = new Padding(0, 6, 4, 0)
            };
            var bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                BackColor = AppBack,
                WrapContents = false,
                Padding = new Padding(0, 8, 0, 0)
            };
            btnAdd = MakeButton("+ Add", true, 96);
            btnEdit = MakeButton("Edit", false, 80);
            btnReset = MakeButton("New entry", false, 100);
            btnDelete = MakeButton("Delete", false, 80);
            btnClear = MakeButton("Clear filter", false, 110);
            btnAdd.Click += (s, e) => AddEntry();
            btnEdit.Click += (s, e) => EditSelected();
            btnDelete.Click += (s, e) => DeleteSelected();
            btnClear.Click += (s, e) => ClearFilters();
            btnReset.Click += (s, e) => { ResetForm(); dgv.ClearSelection(); };

            rangePanel = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Visible = false, Margin = new Padding(14, 0, 0, 0), BackColor = AppBack };
            dtpFrom = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd-MM-yyyy", Width = 110, Margin = new Padding(0, 6, 10, 0) };
            dtpTo = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd-MM-yyyy", Width = 110, Margin = new Padding(0, 6, 0, 0) };
            dtpFrom.Value = DateTime.Today.AddDays(-29);
            dtpTo.Value = DateTime.Today;
            dtpFrom.ValueChanged += (s, e) => { if (!loading) Reload(); };
            dtpTo.ValueChanged += (s, e) => { if (!loading) Reload(); };
            rangePanel.Controls.Add(new Label { Text = "From", AutoSize = true, ForeColor = TextMuted, Margin = new Padding(0, 10, 6, 0) });
            rangePanel.Controls.Add(dtpFrom);
            rangePanel.Controls.Add(new Label { Text = "To", AutoSize = true, ForeColor = TextMuted, Margin = new Padding(0, 10, 6, 0) });
            rangePanel.Controls.Add(dtpTo);

            bar.Controls.Add(btnAdd);
            bar.Controls.Add(btnEdit);
            bar.Controls.Add(btnDelete);
            bar.Controls.Add(btnReset);
            bar.Controls.Add(btnClear);
            bar.Controls.Add(rangePanel);
            wrap.Controls.Add(bar);
            wrap.Controls.Add(lblFinalBalance);
            return wrap;
        }

        private void BuildGrid()
        {
            dgv = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                MultiSelect = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = RowLine,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = HeaderTextHeight + FilterHeight + 8,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
            };
            dgv.ColumnHeadersDefaultCellStyle.BackColor = BlueTint;
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = BlueColor;
            dgv.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9F);
            dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = BlueTint;
            dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor = BlueColor;
            dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.TopLeft;
            dgv.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 7, 4, 0);
            dgv.DefaultCellStyle.ForeColor = TextDark;
            dgv.DefaultCellStyle.SelectionBackColor = BlueTint;
            dgv.DefaultCellStyle.SelectionForeColor = TextDark;
            dgv.DefaultCellStyle.Padding = new Padding(3, 5, 3, 5);
            dgv.DefaultCellStyle.WrapMode = DataGridViewTriState.True;

            AddColumn("sl", "Sl. No.", 60, false);
            AddColumn("date", "Date", 130, false);
            AddColumn("bill", "Bill No.", 120, false);
            AddColumn("party", "Party Name", 200, true);
            AddColumn("desc", "Description", 260, true);
            AddColumn("mode", "Payment Mode", 105, false);
            AddColumn("ref", "Cheque No. / Transaction ID", 150, false);
            AddColumn("amount", "Amount", 130, false);
            dgv.Columns["amount"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            dgv.Columns["amount"].HeaderCell.Style.Alignment = DataGridViewContentAlignment.TopRight;
            dgv.Columns["amount"].DefaultCellStyle.Font = fontAmount;
            dgv.Columns["sl"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dgv.Columns["sl"].HeaderCell.Style.Alignment = DataGridViewContentAlignment.TopCenter;

            // the filters live inside the header, under the heading text
            cbDate = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            cbDate.Items.AddRange(new object[] { "Last 30 days", "This month", "Date range" });
            cbDate.SelectedIndex = 0;
            cbDate.SelectedIndexChanged += (s, e) => { if (!loading) { rangePanel.Visible = cbDate.SelectedIndex == 2; Reload(); } };

            tbBill = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbDesc = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbBill.TextChanged += (s, e) => Typing();
            tbDesc.TextChanged += (s, e) => Typing();

            cbParty = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDown,
                AutoCompleteMode = AutoCompleteMode.SuggestAppend,
                AutoCompleteSource = AutoCompleteSource.ListItems
            };
            cbParty.SelectedIndexChanged += (s, e) => { if (!loading) Reload(); };
            cbParty.TextChanged += (s, e) => Typing();

            tbSl = new TextBox { BorderStyle = BorderStyle.FixedSingle, TextAlign = HorizontalAlignment.Center };
            tbRefF = new TextBox { BorderStyle = BorderStyle.FixedSingle };
            tbAmountF = new TextBox { BorderStyle = BorderStyle.FixedSingle, TextAlign = HorizontalAlignment.Right };
            tbSl.TextChanged += (s, e) => Typing();
            tbRefF.TextChanged += (s, e) => Typing();
            tbAmountF.TextChanged += (s, e) => Typing();
            cbMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            cbMode.Items.Add("All");
            cbMode.Items.AddRange(ExpenseRepository.PayModes);
            cbMode.SelectedIndex = 0;
            cbMode.SelectedIndexChanged += (s, e) => { if (!loading) Reload(); };
            var tipsF = new ToolTip();
            tipsF.SetToolTip(tbAmountF, "Part of the amount. Start with + for income only or - for spent only (for example -500).");
            tipsF.SetToolTip(tbSl, "Serial number (as numbered for the selected dates)");

            foreach (Control c in new Control[] { tbSl, cbDate, tbBill, cbParty, tbDesc, cbMode, tbRefF, tbAmountF })
            {
                c.Font = fontBase;
                dgv.Controls.Add(c);
            }

            dgv.ColumnWidthChanged += (s, e) => PositionFilters();
            dgv.SizeChanged += (s, e) => { FitColumns(); PositionFilters(); };
            dgv.Scroll += (s, e) => PositionFilters();
            dgv.SelectionChanged += (s, e) =>
            {
                if (rebuilding) return;
                var picked = dgv.CurrentRow == null || !dgv.CurrentRow.Selected ? null : dgv.CurrentRow.Tag as ExpenseEntry;
                if (picked != null) FillForm(picked);
            };
            dgv.CellFormatting += GridCellFormatting;
            dgv.HandleCreated += (s, e) => { FitColumns(); PositionFilters(); };
        }

        private void AddColumn(string name, string heading, int width, bool stretch)
        {
            var c = new DataGridViewTextBoxColumn
            {
                Name = name,
                HeaderText = heading,
                Width = width,
                MinimumWidth = 50,
                SortMode = DataGridViewColumnSortMode.NotSortable,
                Tag = stretch
            };
            dgv.Columns.Add(c);
        }

        // Party and Description take what is left of the width.
        private void FitColumns()
        {
            if (dgv == null || dgv.Columns.Count == 0 || dgv.ClientSize.Width <= 0)
            {
                return;
            }
            int fixedWidth = dgv.Columns.Cast<DataGridViewColumn>().Where(c => !(bool)c.Tag).Sum(c => c.Width);
            int free = dgv.ClientSize.Width - fixedWidth - SystemInformation.VerticalScrollBarWidth;
            var stretch = dgv.Columns.Cast<DataGridViewColumn>().Where(c => (bool)c.Tag).ToList();
            if (stretch.Count == 0 || free < stretch.Count * 120)
            {
                return;
            }
            // description gets a little more than the party name
            int party = (int)(free * 0.4);
            dgv.Columns["party"].Width = party;
            dgv.Columns["desc"].Width = free - party;
        }

        private void PositionFilters()
        {
            if (dgv == null || cbDate == null || !dgv.IsHandleCreated)
            {
                return;
            }
            Place(tbSl, "sl");
            Place(cbDate, "date");
            Place(tbBill, "bill");
            Place(cbParty, "party");
            Place(tbDesc, "desc");
            Place(cbMode, "mode");
            Place(tbRefF, "ref");
            Place(tbAmountF, "amount");
        }

        private void Place(Control c, string column)
        {
            var rect = dgv.GetColumnDisplayRectangle(dgv.Columns[column].Index, false);
            bool visible = rect.Width > 8;
            c.Visible = visible;
            if (visible)
            {
                c.SetBounds(rect.X + 3, HeaderTextHeight, rect.Width - 7, FilterHeight);
            }
        }

        private Control BuildBalanceBar()
        {
            var bar = new Panel { Dock = DockStyle.Bottom, Height = 58, BackColor = BlueTint, Padding = new Padding(14, 8, 14, 8) };
            lblBalance = new Label { Dock = DockStyle.Right, Width = 270, TextAlign = ContentAlignment.MiddleRight, Font = new Font("Segoe UI Semibold", 13F) };
            lblPeriod = new Label { Dock = DockStyle.Left, Width = 230, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };
            lblCount = new Label { Dock = DockStyle.Left, Width = 90, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };
            var middle = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, BackColor = BlueTint };
            lblIncome = new Label { AutoSize = true, ForeColor = Green, Font = new Font("Segoe UI Semibold", 10F), Margin = new Padding(0, 6, 24, 0) };
            lblSpent = new Label { AutoSize = true, ForeColor = Red, Font = new Font("Segoe UI Semibold", 10F), Margin = new Padding(0, 6, 0, 0) };
            middle.Controls.Add(lblIncome);
            middle.Controls.Add(lblSpent);
            bar.Controls.Add(middle);
            bar.Controls.Add(lblBalance);
            bar.Controls.Add(lblCount);
            bar.Controls.Add(lblPeriod);
            return bar;
        }

        // ==================================================================
        // Filters and data
        // ==================================================================

        private void Typing()
        {
            if (loading)
            {
                return;
            }
            typingTimer.Stop();
            typingTimer.Start();
        }

        private void DateRange(out DateTime from, out DateTime to)
        {
            DateTime today = DateTime.Today;
            switch (cbDate.SelectedIndex)
            {
                case 1:
                    from = new DateTime(today.Year, today.Month, 1);
                    to = from.AddMonths(1).AddDays(-1);
                    break;
                case 2:
                    from = dtpFrom.Value.Date;
                    to = dtpTo.Value.Date;
                    break;
                default:
                    from = today.AddDays(-29);
                    to = today;
                    break;
            }
        }

        private void RefreshPartyFilter()
        {
            string keep = cbParty.Text;
            loading = true;
            try
            {
                cbParty.Items.Clear();
                cbParty.Items.AddRange(repo.GetUsedPartyNames().Cast<object>().ToArray());
                cbParty.Text = keep;
            }
            finally
            {
                loading = false;
            }
        }

        private void Reload()
        {
            if (!dbReady || loading)
            {
                return;
            }
            DateTime from, to;
            DateRange(out from, out to);
            try
            {
                shown = repo.Search(new ExpenseFilter
                {
                    From = from,
                    To = to,
                    Party = cbParty.Text,
                    BillNo = tbBill.Text,
                    Description = tbDesc.Text,
                    PayMode = cbMode.SelectedIndex > 0 ? (cbMode.SelectedItem as string) : null,
                    RefId = tbRefF.Text
                });
                // the serial numbers are those of the selected dates, so a transaction keeps its number while other filters change
                var numbers = new Dictionary<long, int>();
                int n = 0;
                foreach (var x in repo.Search(new ExpenseFilter { From = from, To = to }))
                {
                    numbers[x.Id] = ++n;
                }
                serials = numbers;
                shown = ApplyClientFilters(shown);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The transactions could not be loaded:\n\n" + ex.Message, "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            rebuilding = true;
            dgv.SuspendLayout();
            dgv.Rows.Clear();
            foreach (var e in shown)
            {
                int i = dgv.Rows.Add(
                    SerialOf(e),
                    e.EntryDate.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture),
                    e.BillNo,
                    e.PartyName,
                    e.Description,
                    e.PayMode,
                    e.RefId,
                    (e.IsIncome ? "+ " : "- ") + e.Amount.ToString("#,##0.00", CultureInfo.InvariantCulture));
                dgv.Rows[i].Tag = e;
            }
            dgv.ResumeLayout();
            if (dgv.Rows.Count > 0)
            {
                ScrollToLastRow();
                dgv.ClearSelection();
            }
            rebuilding = false;
            PositionFilters();
            UpdateBalance(from, to);
            UpdateFinalBalance();
            SetEditButtons();
        }

        // Scrolls to the newest transaction. When the grid has no room yet to show rows (the page is still being
        // laid out the first time it opens) the grid would throw "No room is available to display rows", so it is skipped.
        private void ScrollToLastRow()
        {
            if (!dgv.IsHandleCreated || !dgv.Visible || dgv.Rows.Count == 0 ||
                dgv.ClientSize.Height <= dgv.ColumnHeadersHeight + 30)
            {
                return;
            }
            try
            {
                dgv.FirstDisplayedScrollingRowIndex = dgv.Rows.Count - 1;
            }
            catch (InvalidOperationException)
            {
                // still no room: the rows simply stay at the top
            }
        }

        private int SerialOf(ExpenseEntry e)
        {
            int no;
            return serials.TryGetValue(e.Id, out no) ? no : 0;
        }

        // Serial number and amount are matched here (they are not stored as text).
        private List<ExpenseEntry> ApplyClientFilters(List<ExpenseEntry> list)
        {
            string sl = tbSl.Text.Trim();
            if (sl.Length > 0)
            {
                list = list.Where(x => SerialOf(x).ToString(CultureInfo.InvariantCulture).Contains(sl)).ToList();
            }
            string amount = tbAmountF.Text.Trim().Replace(",", "");
            if (amount.Length > 0)
            {
                bool? income = null;
                if (amount[0] == '+') { income = true; amount = amount.Substring(1).Trim(); }
                else if (amount[0] == '-') { income = false; amount = amount.Substring(1).Trim(); }
                list = list.Where(x => (!income.HasValue || x.IsIncome == income.Value) &&
                                       x.Amount.ToString("0.##", CultureInfo.InvariantCulture).Contains(amount)).ToList();
            }
            return list;
        }

        private void GridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex != dgv.Columns["amount"].Index)
            {
                return;
            }
            var entry = dgv.Rows[e.RowIndex].Tag as ExpenseEntry;
            if (entry != null)
            {
                var color = entry.IsIncome ? Green : Red;
                e.CellStyle.ForeColor = color;
                e.CellStyle.SelectionForeColor = color;
            }
        }

        private void UpdateBalance(DateTime from, DateTime to)
        {
            double income = shown.Where(x => x.IsIncome).Sum(x => x.Amount);
            double spent = shown.Where(x => !x.IsIncome).Sum(x => x.Amount);
            double balance = income - spent;
            lblPeriod.Text = from.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture) + "  to  " + to.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture);
            lblCount.Text = shown.Count + (shown.Count == 1 ? " entry" : " entries");
            lblIncome.Text = "Income  + " + income.ToString("#,##0.00", CultureInfo.InvariantCulture);
            lblSpent.Text = "Spent  - " + spent.ToString("#,##0.00", CultureInfo.InvariantCulture);
            lblBalance.Text = "Balance  " + (balance >= 0 ? "+ " : "- ") + Math.Abs(balance).ToString("#,##0.00", CultureInfo.InvariantCulture);
            lblBalance.ForeColor = balance >= 0 ? Green : Red;
        }

        // The balance of all entries, not only of the rows that are shown.
        private void UpdateFinalBalance()
        {
            try
            {
                double total = repo.GetOverallBalance();
                lblFinalBalance.Text = "Final balance (all entries)  " + (total >= 0 ? "+ " : "- ") + Math.Abs(total).ToString("#,##0.00", CultureInfo.InvariantCulture);
                lblFinalBalance.ForeColor = total >= 0 ? Green : Red;
            }
            catch
            {
                lblFinalBalance.Text = "";
            }
        }

        private void ClearFilters()
        {
            loading = true;
            try
            {
                cbDate.SelectedIndex = 0;
                rangePanel.Visible = false;
                dtpFrom.Value = DateTime.Today.AddDays(-29);
                dtpTo.Value = DateTime.Today;
                cbParty.Text = "";
                cbParty.SelectedIndex = -1;
                tbBill.Text = "";
                tbDesc.Text = "";
                tbSl.Text = "";
                tbRefF.Text = "";
                tbAmountF.Text = "";
                cbMode.SelectedIndex = 0;
            }
            finally
            {
                loading = false;
            }
            typingTimer.Stop();
            Reload();
        }

        // ==================================================================
        // Add, edit, delete
        // ==================================================================

        private void AddEntry()
        {
            if (!dbReady)
            {
                return;
            }
            var entry = ReadForm();
            if (entry == null)
            {
                return;
            }
            entry.Id = 0;
            try
            {
                repo.Add(entry);
                ShowDateOfEntry(entry.EntryDate);
                ResetForm();
                RefreshPartyFilter();
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The transaction could not be saved:\n\n" + ex.Message, "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Saves the form over the transaction that was picked in the grid.
        private void EditSelected()
        {
            if (editingId <= 0)
            {
                Warn("Click a transaction in the grid first, change it above, then press Edit.");
                return;
            }
            var entry = ReadForm();
            if (entry == null)
            {
                return;
            }
            try
            {
                repo.Update(entry);
                ShowDateOfEntry(entry.EntryDate);
                ResetForm();
                RefreshPartyFilter();
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The transaction could not be saved:\n\n" + ex.Message, "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // A new entry outside the dates on screen would seem to be lost: the date filter is widened to a range that has it.
        private void ShowDateOfEntry(DateTime date)
        {
            DateTime from, to;
            DateRange(out from, out to);
            if (date.Date >= from && date.Date <= to)
            {
                return;
            }
            loading = true;
            try
            {
                dtpFrom.Value = date.Date < from ? date.Date : from;
                dtpTo.Value = date.Date > to ? date.Date : to;
                cbDate.SelectedIndex = 2;
                rangePanel.Visible = true;
            }
            finally
            {
                loading = false;
            }
        }

        private void DeleteSelected()
        {
            var entry = shown.FirstOrDefault(x => x.Id == editingId);
            if (entry == null)
            {
                Warn("Click a transaction in the grid first.");
                return;
            }
            string what = entry.PartyName + "  " + (entry.IsIncome ? "+" : "-") + entry.Amount.ToString("#,##0.00", CultureInfo.InvariantCulture);
            if (MessageBox.Show(this, "Delete this transaction?\n\n" + what, "Expense Tracker", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }
            try
            {
                repo.Delete(entry.Id);
                ResetForm();
                RefreshPartyFilter();
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The transaction could not be deleted:\n\n" + ex.Message, "Expense Tracker", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}