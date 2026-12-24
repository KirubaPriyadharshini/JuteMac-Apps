using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // A purchase order typed in by hand (no PDF): the client, the number, the date, the columns and the number of empty rows.
    public class PoManualDialog : Form
    {
        private readonly List<Party> clients;
        private readonly ComboBox cbClient = new ComboBox();
        private readonly TextBox tbNumber = new TextBox();
        private readonly DateTimePicker dtpDate = new DateTimePicker();
        private readonly TextBox tbColumns = new TextBox();
        private readonly NumericUpDown numRows = new NumericUpDown();

        public Party Client { get { return cbClient.SelectedIndex >= 0 ? clients[cbClient.SelectedIndex] : null; } }
        public string PoNumber { get { return tbNumber.Text.Trim(); } }
        public string PoDate { get { return dtpDate.Value.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture); } }
        public string[] Columns
        {
            get { return tbColumns.Text.Split(',').Select(c => c.Trim()).Where(c => c.Length > 0).ToArray(); }
        }
        public int RowCount { get { return (int)numRows.Value; } }

        public PoManualDialog(List<Party> clientList, string presetClient)
        {
            clients = clientList ?? new List<Party>();
            Text = "New purchase order";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 270);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9F);

            int y = 16;
            Controls.Add(new Label { Text = "Client *", Left = 16, Top = y + 4, Width = 110 });
            cbClient.SetBounds(130, y, 410, 24);
            cbClient.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (var c in clients) cbClient.Items.Add(c.Name);
            if (presetClient != null) cbClient.SelectedIndex = clients.FindIndex(c => c.Name == presetClient);
            Controls.Add(cbClient);
            y += 36;
            Controls.Add(new Label { Text = "PO number", Left = 16, Top = y + 4, Width = 110 });
            tbNumber.SetBounds(130, y, 250, 24);
            Controls.Add(tbNumber);
            y += 36;
            Controls.Add(new Label { Text = "PO date", Left = 16, Top = y + 4, Width = 110 });
            dtpDate.SetBounds(130, y, 130, 24);
            dtpDate.Format = DateTimePickerFormat.Custom;
            dtpDate.CustomFormat = "dd-MM-yyyy";
            Controls.Add(dtpDate);
            y += 36;
            Controls.Add(new Label { Text = "Columns", Left = 16, Top = y + 4, Width = 110 });
            tbColumns.SetBounds(130, y, 410, 24);
            tbColumns.Text = "Sl No, Item Code, Description, HSN, Qty, Unit Price";
            Controls.Add(tbColumns);
            y += 26;
            Controls.Add(new Label { Text = "Separate the column names with commas. Item code, description and quantity are recognised by their names.", Left = 130, Top = y, Width = 410, Height = 32, ForeColor = Color.FromArgb(102, 120, 136) });
            y += 36;
            Controls.Add(new Label { Text = "Empty rows", Left = 16, Top = y + 4, Width = 110 });
            numRows.SetBounds(130, y, 70, 24);
            numRows.Minimum = 1;
            numRows.Maximum = 200;
            numRows.Value = 3;
            Controls.Add(numRows);

            var ok = new Button { Text = "Create", Width = 100, Height = 32, Left = 340, Top = 222, FlatStyle = FlatStyle.Flat, BackColor = ColorTranslator.FromHtml("#FF7E68"), ForeColor = Color.White, UseVisualStyleBackColor = false };
            ok.FlatAppearance.BorderSize = 0;
            var cancel = new Button { Text = "Cancel", Width = 90, Height = 32, Left = 450, Top = 222, FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = ColorTranslator.FromHtml("#07689F"), UseVisualStyleBackColor = false, DialogResult = DialogResult.Cancel };
            cancel.FlatAppearance.BorderColor = ColorTranslator.FromHtml("#07689F");
            ok.Click += (s, e) =>
            {
                if (Client == null) { MessageBox.Show(this, "Choose the client.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
                if (Columns.Length == 0) { MessageBox.Show(this, "Type at least one column name.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(ok);
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }
    }
}
