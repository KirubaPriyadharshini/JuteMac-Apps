using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Shows every change of 'Quantity Completed' of one purchase order, newest first.
    public class PoHistoryDialog : Form
    {
        public PoHistoryDialog(PurchaseOrder order, List<PoHistoryEntry> entries)
        {
            var blue = ColorTranslator.FromHtml("#07689F");
            var tint = ColorTranslator.FromHtml("#E4F0F7");
            var line = ColorTranslator.FromHtml("#EAF0F4");
            var dark = ColorTranslator.FromHtml("#1E2B37");
            var muted = ColorTranslator.FromHtml("#667888");

            Text = "History - " + order.FileName;
            Font = new Font("Segoe UI", 9F);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(760, 460);
            MinimumSize = new Size(560, 320);
            BackColor = Color.White;
            ShowInTaskbar = false;

            var title = new Label
            {
                Dock = DockStyle.Top,
                Height = 44,
                Padding = new Padding(14, 0, 0, 0),
                Text = order.ClientName + "  -  " + order.FileName,
                Font = new Font("Segoe UI Semibold", 11F),
                ForeColor = blue,
                TextAlign = ContentAlignment.MiddleLeft
            };

            var note = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 34,
                Padding = new Padding(14, 0, 0, 0),
                Text = entries.Count == 0 ? "Nothing has been changed yet." : entries.Count + (entries.Count == 1 ? " change" : " changes") + " recorded.",
                ForeColor = muted,
                TextAlign = ContentAlignment.MiddleLeft
            };

            var grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                EnableHeadersVisualStyles = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = line,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
            };
            grid.ColumnHeadersDefaultCellStyle.BackColor = blue;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = blue;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9F);
            grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 6, 4, 6);
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            grid.DefaultCellStyle.ForeColor = dark;
            grid.DefaultCellStyle.SelectionBackColor = tint;
            grid.DefaultCellStyle.SelectionForeColor = dark;
            grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.DefaultCellStyle.Padding = new Padding(4, 3, 4, 3);
            grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopLeft;

            grid.Columns.Add("time", "Modified date");
            grid.Columns.Add("item", "Item");
            grid.Columns.Add("old", "Old quantity");
            grid.Columns.Add("new", "New quantity");
            grid.Columns.Add("status", "Status after");
            grid.Columns.Add("by", "Changed by");
            grid.Columns["time"].FillWeight = 26;
            grid.Columns["item"].FillWeight = 46;
            grid.Columns["old"].FillWeight = 14;
            grid.Columns["new"].FillWeight = 14;
            grid.Columns["status"].FillWeight = 20;
            grid.Columns["by"].FillWeight = 20;
            grid.Columns["old"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            grid.Columns["new"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;

            foreach (var entry in entries)
            {
                DateTime when;
                string time = DateTime.TryParse(entry.ChangedOn, CultureInfo.InvariantCulture, DateTimeStyles.None, out when)
                    ? when.ToString("dd MMM yyyy, hh:mm tt", CultureInfo.CurrentCulture)
                    : entry.ChangedOn;
                grid.Rows.Add(time, entry.ItemLabel,
                    entry.OldQty.ToString("0.####", CultureInfo.CurrentCulture),
                    entry.NewQty.ToString("0.####", CultureInfo.CurrentCulture),
                    entry.StatusAfter, entry.ChangedBy);
            }

            var close = new Button
            {
                Text = "Close",
                DialogResult = DialogResult.Cancel,
                FlatStyle = FlatStyle.Flat,
                Dock = DockStyle.Right,
                Width = 100,
                BackColor = Color.White,
                ForeColor = blue,
                Font = new Font("Segoe UI Semibold", 9.5F)
            };
            close.FlatAppearance.BorderColor = blue;
            var bottom = new Panel { Dock = DockStyle.Bottom, Height = 48, Padding = new Padding(10) };
            bottom.Controls.Add(close);

            Controls.Add(grid);
            Controls.Add(note);
            Controls.Add(bottom);
            Controls.Add(title);
            CancelButton = close;
        }
    }
}