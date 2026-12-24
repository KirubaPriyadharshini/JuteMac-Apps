using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Upload form: invoice number, then the signed invoice, signed DC, signed packing list, e-way slip and LR.
    // The files can be added to an invoice that was made in this application or to an old one (an invoice number the application
    // does not know). For an old one the client, purchase orders, date and total are asked, and an invoice record is made, so that
    // it is listed, shows in the invoices of its purchase orders and can get payments.
    public class InvoiceDocsDialog : Form
    {
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        private readonly InvoiceRepository repo;
        private readonly List<Party> clients;
        private readonly TextBox tbNumber = new TextBox();
        private readonly ComboBox cbYear = new ComboBox();
        private readonly Label lblFound = new Label();
        private readonly Dictionary<string, TextBox> files = new Dictionary<string, TextBox>();
        private readonly Dictionary<string, List<string>> picked = new Dictionary<string, List<string>>();   // the files chosen for each document
        private readonly GroupBox oldBox = new GroupBox();
        private readonly ComboBox cbClient = new ComboBox();
        private readonly CheckedListBox clbPos = new CheckedListBox();
        private readonly DateTimePicker dtpDate = new DateTimePicker();
        private readonly TextBox tbTotal = new TextBox();
        private InvoiceListRow existing;

        private static readonly string[] Kinds = { "Signed invoice", "Signed DC", "Signed packing list", "E-way slip", "LR" };

        public bool Saved { get; private set; }

        public InvoiceDocsDialog(InvoiceRepository repository, List<Party> clientList, string presetNumber, string presetYear)
        {
            repo = repository;
            clients = clientList ?? new List<Party>();
            Text = "Upload invoice documents";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(640, 640);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F);

            int y = 14;
            Controls.Add(new Label { Text = "Invoice number", Left = 16, Top = y + 4, Width = 110, ForeColor = TextDark });
            tbNumber.SetBounds(130, y, 70, 24);
            tbNumber.Text = presetNumber ?? "";
            tbNumber.TextChanged += (s, e) => LookUp();
            Controls.Add(tbNumber);
            Controls.Add(new Label { Text = "/", Left = 204, Top = y + 4, Width = 10, ForeColor = TextDark });
            cbYear.SetBounds(216, y, 70, 24);
            cbYear.DropDownStyle = ComboBoxStyle.DropDownList;
            try { foreach (var fy in repo.GetFinYears()) cbYear.Items.Add(fy); }
            catch { cbYear.Items.Add(FinancialYear.Of(DateTime.Today)); }
            if (!string.IsNullOrEmpty(presetYear) && !cbYear.Items.Contains(presetYear)) cbYear.Items.Add(presetYear);
            cbYear.SelectedItem = string.IsNullOrEmpty(presetYear) ? FinancialYear.Of(DateTime.Today) : presetYear;
            if (cbYear.SelectedIndex < 0 && cbYear.Items.Count > 0) cbYear.SelectedIndex = 0;
            cbYear.SelectedIndexChanged += (s, e) => LookUp();
            Controls.Add(cbYear);
            lblFound.SetBounds(296, y + 3, 330, 20);
            lblFound.ForeColor = TextMuted;
            Controls.Add(lblFound);
            y += 40;

            foreach (var kind in Kinds)
            {
                var box = new TextBox { ReadOnly = true, Left = 150, Top = y, Width = 360 };
                var browse = new Button { Text = "Browse...", Left = 518, Top = y - 1, Width = 80, Height = 26, FlatStyle = FlatStyle.System };
                var clear = new Button { Text = "X", Left = 602, Top = y - 1, Width = 26, Height = 26, FlatStyle = FlatStyle.System };
                string k = kind;
                browse.Click += (s, e) => Choose(k);
                clear.Click += (s, e) => SetFiles(k, new List<string>());
                Controls.Add(new Label { Text = kind, Left = 16, Top = y + 4, Width = 130, ForeColor = TextDark });
                Controls.Add(box);
                Controls.Add(browse);
                Controls.Add(clear);
                files[kind] = box;
                picked[kind] = new List<string>();
                y += 34;
            }
            Controls.Add(new Label
            {
                Text = "You can choose several files for one document: they are named ..._1, ..._2 and replace the earlier upload. A signed PDF replaces the PDF made from the Excel / Word file; other types (photo, Word...) are kept beside it.",
                Left = 16, Top = y, Width = 610, Height = 20, ForeColor = TextMuted
            });
            y += 28;

            oldBox.Text = "This invoice is not in the application - details of the old invoice";
            oldBox.SetBounds(16, y, 612, 236);
            oldBox.Visible = false;
            oldBox.Controls.Add(new Label { Text = "Client", Left = 12, Top = 28, Width = 90 });
            cbClient.SetBounds(110, 24, 480, 24);
            cbClient.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (var c in clients) cbClient.Items.Add(c.Name);
            cbClient.SelectedIndexChanged += (s, e) => LoadPos();
            oldBox.Controls.Add(cbClient);
            oldBox.Controls.Add(new Label { Text = "Purchase order(s)", Left = 12, Top = 58, Width = 95 });
            clbPos.SetBounds(110, 56, 480, 96);
            clbPos.CheckOnClick = true;
            oldBox.Controls.Add(clbPos);
            oldBox.Controls.Add(new Label { Text = "Invoice date", Left = 12, Top = 166, Width = 90 });
            dtpDate.SetBounds(110, 162, 130, 24);
            dtpDate.Format = DateTimePickerFormat.Custom;
            dtpDate.CustomFormat = "dd-MM-yyyy";
            oldBox.Controls.Add(dtpDate);
            oldBox.Controls.Add(new Label { Text = "Invoice total", Left = 270, Top = 166, Width = 80 });
            tbTotal.SetBounds(355, 162, 120, 24);
            tbTotal.TextAlign = HorizontalAlignment.Right;
            oldBox.Controls.Add(tbTotal);
            oldBox.Controls.Add(new Label { Text = "Total with tax, as printed on the invoice (payments are checked against it).", Left = 12, Top = 198, Width = 580, ForeColor = TextMuted });
            Controls.Add(oldBox);

            var upload = new Button { Text = "Upload", Width = 110, Height = 32, Left = 410, Top = 596, FlatStyle = FlatStyle.Flat, BackColor = Coral, ForeColor = Color.White, UseVisualStyleBackColor = false };
            upload.FlatAppearance.BorderSize = 0;
            var cancel = new Button { Text = "Cancel", Width = 90, Height = 32, Left = 530, Top = 596, FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = BlueColor, UseVisualStyleBackColor = false, DialogResult = DialogResult.Cancel };
            cancel.FlatAppearance.BorderColor = BlueColor;
            upload.Click += (s, e) => Upload();
            Controls.Add(upload);
            Controls.Add(cancel);
            CancelButton = cancel;
            LookUp();
        }

        private bool TryNumber(out int number)
        {
            return int.TryParse(tbNumber.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out number) && number > 0;
        }

        private void LookUp()
        {
            int number;
            existing = null;
            if (!TryNumber(out number))
            {
                lblFound.Text = "Type the invoice number (digits).";
                oldBox.Visible = false;
                return;
            }
            try
            {
                existing = repo.FindByNumber(number, cbYear.Text);
            }
            catch (Exception ex)
            {
                lblFound.Text = "Could not read the invoices: " + ex.Message;
                return;
            }
            if (existing != null)
            {
                lblFound.Text = existing.ClientName + "  -  total " + existing.Total.ToString("#,##0.00", CultureInfo.InvariantCulture);
                lblFound.ForeColor = TextMuted;
                oldBox.Visible = false;
            }
            else
            {
                lblFound.Text = "Not known to the application: fill in the old invoice details below.";
                lblFound.ForeColor = Coral;
                oldBox.Visible = true;
            }
        }

        private void LoadPos()
        {
            clbPos.Items.Clear();
            if (cbClient.SelectedIndex < 0) return;
            try
            {
                foreach (var po in repo.GetPurchaseOrdersOfClient(clients[cbClient.SelectedIndex].Code))
                {
                    clbPos.Items.Add(po);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The purchase orders could not be read:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void Choose(string kind)
        {
            using (var dialog = new OpenFileDialog())
            {
                bool signed = kind.StartsWith("Signed", StringComparison.Ordinal);
                dialog.Title = kind + " (you can select several files)";
                dialog.Multiselect = true;
                dialog.Filter = "PDF, images and documents|*.pdf;*.jpg;*.jpeg;*.png;*.tif;*.tiff;*.bmp;*.doc;*.docx;*.xls;*.xlsx|All files|*.*";
                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    SetFiles(kind, dialog.FileNames.OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList());
                }
            }
        }

        private void SetFiles(string kind, List<string> list)
        {
            picked[kind] = list;
            files[kind].Text = list.Count == 0 ? "" : list.Count == 1 ? list[0] : list.Count + " files: " + string.Join("; ", list.Select(Path.GetFileName));
        }

        private void Upload()
        {
            int number;
            if (!TryNumber(out number))
            {
                MessageBox.Show(this, "Type the invoice number.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (picked.Values.All(f => f.Count == 0))
            {
                MessageBox.Show(this, "Choose at least one file.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            foreach (var f in picked.Values.SelectMany(l => l))
            {
                if (!File.Exists(f))
                {
                    MessageBox.Show(this, "The file was not found:\n" + f, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            string numberText = number.ToString("D3", CultureInfo.InvariantCulture);
            string folder;
            try
            {
                if (existing != null)
                {
                    folder = string.IsNullOrEmpty(existing.Folder) ? InvoiceFiles.FolderFor(existing.FinYear, numberText) : existing.Folder;
                    numberText = existing.InvoiceNoText;
                }
                else
                {
                    if (cbClient.SelectedIndex < 0)
                    {
                        MessageBox.Show(this, "Choose the client of the old invoice.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    if (clbPos.CheckedItems.Count == 0)
                    {
                        MessageBox.Show(this, "Tick the purchase order(s) of the invoice.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    double total;
                    if (!double.TryParse(tbTotal.Text.Replace(",", "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out total) || total <= 0)
                    {
                        MessageBox.Show(this, "Type the invoice total.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        tbTotal.Focus();
                        return;
                    }
                    var client = clients[cbClient.SelectedIndex];
                    if (FinancialYear.Of(dtpDate.Value.Date) != cbYear.Text)
                    {
                        MessageBox.Show(this, "The invoice date is not in the financial year " + cbYear.Text + " (1 April to 31 March). Change the date or the year.",
                            Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    folder = InvoiceFiles.FolderFor(cbYear.Text, numberText);
                    repo.CreateRecord(number, client.Code, client.Name, dtpDate.Value.Date, total,
                        clbPos.CheckedItems.Cast<PoChoice>().Select(p => p.Id).ToList(), folder);
                }

                Directory.CreateDirectory(folder);
                InvoiceFiles.AttachSignedFiles(folder, InvoiceFiles.SignedInvoice, numberText, picked["Signed invoice"]);
                InvoiceFiles.AttachSignedFiles(folder, InvoiceFiles.SignedDc, numberText, picked["Signed DC"]);
                InvoiceFiles.AttachSignedFiles(folder, InvoiceFiles.SignedPacking, numberText, picked["Signed packing list"]);
                InvoiceFiles.AttachDocuments(folder, InvoiceFiles.EwayName, numberText, picked["E-way slip"]);
                InvoiceFiles.AttachDocuments(folder, InvoiceFiles.LrName, numberText, picked["LR"]);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The files could not be stored:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Saved = true;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
