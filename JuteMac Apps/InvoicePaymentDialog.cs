using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Payments received for one invoice. A part payment is allowed; every payment is also added to the expense tracker as income.
    // The items of the purchase orders become Completed when the payments reach the invoice total.
    public class InvoicePaymentDialog : Form
    {
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        private readonly InvoiceRepository repo;
        private InvoiceListRow inv;
        private readonly Label lblSummary = new Label();
        private readonly DataGridView grid = new DataGridView();
        private readonly DateTimePicker dtpDate = new DateTimePicker();
        private readonly TextBox tbAmount = new TextBox();
        private readonly ComboBox cbMode = new ComboBox();
        private readonly TextBox tbRef = new TextBox();
        private readonly TextBox tbNote = new TextBox();
        private readonly Label lblRef = new Label();

        // Purchase orders whose items are all completed after a payment.
        public List<long> FinishedPos { get; private set; }
        public bool Changed { get; private set; }

        public InvoicePaymentDialog(InvoiceRepository repository, InvoiceListRow invoice)
        {
            repo = repository;
            inv = invoice;
            FinishedPos = new List<long>();
            Text = "Payment - invoice " + inv.InvoiceRefText;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(640, 520);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F);

            lblSummary.SetBounds(16, 12, 610, 40);
            lblSummary.Font = new Font("Segoe UI Semibold", 10F);
            Controls.Add(lblSummary);

            grid.SetBounds(16, 58, 608, 150);
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.RowHeadersVisible = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;
            grid.BackgroundColor = Color.White;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.Columns.Add("d", "Date");
            grid.Columns.Add("a", "Amount");
            grid.Columns.Add("m", "Mode");
            grid.Columns.Add("r", "Cheque no. / transaction id");
            grid.Columns["a"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            Controls.Add(grid);

            var del = new Button { Text = "Delete selected payment", Left = 16, Top = 212, Width = 180, Height = 28, FlatStyle = FlatStyle.System };
            del.Click += (s, e) => DeleteSelected();
            Controls.Add(del);

            var box = new GroupBox { Text = "Payment received", Left = 16, Top = 250, Width = 608, Height = 210 };
            box.Controls.Add(new Label { Text = "Date", Left = 12, Top = 30, Width = 90 });
            dtpDate.SetBounds(110, 26, 130, 24);
            dtpDate.Format = DateTimePickerFormat.Custom;
            dtpDate.CustomFormat = "dd-MM-yyyy";
            box.Controls.Add(dtpDate);
            box.Controls.Add(new Label { Text = "Amount", Left = 270, Top = 30, Width = 60 });
            tbAmount.SetBounds(335, 26, 120, 24);
            tbAmount.TextAlign = HorizontalAlignment.Right;
            box.Controls.Add(tbAmount);
            box.Controls.Add(new Label { Text = "Payment mode", Left = 12, Top = 64, Width = 95 });
            cbMode.SetBounds(110, 60, 130, 24);
            cbMode.DropDownStyle = ComboBoxStyle.DropDownList;
            cbMode.Items.AddRange(ExpenseRepository.PayModes);
            cbMode.SelectedIndex = 0;
            cbMode.SelectedIndexChanged += (s, e) => lblRef.Text = cbMode.Text == ExpenseRepository.Cheque ? "Cheque no." : (cbMode.Text == ExpenseRepository.Upi || cbMode.Text == ExpenseRepository.BankTransfer) ? "Transaction id" : "Reference";
            box.Controls.Add(cbMode);
            lblRef.Text = "Reference";
            lblRef.SetBounds(270, 64, 90, 20);
            box.Controls.Add(lblRef);
            tbRef.SetBounds(365, 60, 225, 24);
            box.Controls.Add(tbRef);
            box.Controls.Add(new Label { Text = "Note", Left = 12, Top = 98, Width = 90 });
            tbNote.SetBounds(110, 94, 480, 24);
            box.Controls.Add(tbNote);
            box.Controls.Add(new Label
            {
                Text = "Added to the Expense Tracker as income. Items of the purchase order(s) become Completed when the payments reach the invoice total.",
                Left = 12, Top = 128, Width = 580, Height = 36, ForeColor = TextMuted
            });
            var add = new Button { Text = "Add payment", Left = 12, Top = 168, Width = 130, Height = 32, FlatStyle = FlatStyle.Flat, BackColor = Coral, ForeColor = Color.White, UseVisualStyleBackColor = false };
            add.FlatAppearance.BorderSize = 0;
            add.Click += (s, e) => AddPayment();
            box.Controls.Add(add);
            Controls.Add(box);

            var close = new Button { Text = "Close", Left = 534, Top = 474, Width = 90, Height = 32, FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = BlueColor, UseVisualStyleBackColor = false, DialogResult = DialogResult.OK };
            close.FlatAppearance.BorderColor = BlueColor;
            Controls.Add(close);
            AcceptButton = null;
            CancelButton = close;
            Reload();
        }

        private void Reload()
        {
            inv = repo.GetInvoiceRow(inv.Id) ?? inv;
            lblSummary.Text = inv.ClientName + "\nTotal " + inv.Total.ToString("#,##0.00", CultureInfo.InvariantCulture) +
                              "    Received " + inv.Paid.ToString("#,##0.00", CultureInfo.InvariantCulture) +
                              "    Balance " + inv.Balance.ToString("#,##0.00", CultureInfo.InvariantCulture);
            lblSummary.ForeColor = inv.Balance <= 0.005 ? ColorTranslator.FromHtml("#2E8B57") : Color.FromArgb(30, 43, 55);
            grid.Rows.Clear();
            foreach (var p in repo.GetPayments(inv.Id))
            {
                int i = grid.Rows.Add(p.PayDate.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture),
                    p.Amount.ToString("#,##0.00", CultureInfo.InvariantCulture), p.PayMode, p.RefId);
                grid.Rows[i].Tag = p;
            }
            tbAmount.Text = inv.Balance > 0.005 ? inv.Balance.ToString("0.00", CultureInfo.InvariantCulture) : "";
        }

        private void AddPayment()
        {
            double amount;
            if (!double.TryParse(tbAmount.Text.Replace(",", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out amount) || amount <= 0)
            {
                MessageBox.Show(this, "Type the amount received.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbAmount.Focus();
                return;
            }
            amount = Math.Round(amount, 2);
            if (amount > inv.Balance + 0.005 &&
                MessageBox.Show(this, "The amount is more than the balance (" + inv.Balance.ToString("#,##0.00", CultureInfo.InvariantCulture) + "). Add it anyway?",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }
            if (cbMode.Text != ExpenseRepository.Cash && tbRef.Text.Trim().Length == 0 &&
                MessageBox.Show(this, "No " + lblRef.Text.ToLowerInvariant() + " was typed. Add the payment without it?",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                tbRef.Focus();
                return;
            }
            try
            {
                var finished = repo.AddPayment(new InvoicePayment
                {
                    InvoiceId = inv.Id, PayDate = dtpDate.Value.Date, Amount = amount,
                    PayMode = cbMode.Text, RefId = tbRef.Text, Note = tbNote.Text
                }, inv);
                FinishedPos.AddRange(finished);
                Changed = true;
                tbRef.Text = "";
                tbNote.Text = "";
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The payment could not be saved:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void DeleteSelected()
        {
            if (grid.CurrentRow == null) return;
            var p = grid.CurrentRow.Tag as InvoicePayment;
            if (p == null) return;
            if (MessageBox.Show(this, "Delete this payment of " + p.Amount.ToString("#,##0.00", CultureInfo.InvariantCulture) +
                    "? It is also removed from the Expense Tracker.", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }
            try
            {
                repo.DeletePayment(p.Id);
                Changed = true;
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The payment could not be deleted:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
