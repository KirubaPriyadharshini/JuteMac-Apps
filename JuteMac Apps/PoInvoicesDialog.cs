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
    // Every invoice that has items of one purchase order. The PDF files of the selected invoice can be opened;
    // when they are not made yet they can be made here (on request).
    public class PoInvoicesDialog : Form
    {
        private readonly List<InvoiceListRow> rows;
        private readonly DataGridView grid;
        private readonly ListBox files;
        private readonly Button btnOpen, btnPdf, btnFolder;

        public PoInvoicesDialog(PurchaseOrder order, List<InvoiceListRow> invoices)
        {
            rows = invoices;
            var blue = ColorTranslator.FromHtml("#07689F");
            var tint = ColorTranslator.FromHtml("#E4F0F7");
            var line = ColorTranslator.FromHtml("#EAF0F4");
            var dark = ColorTranslator.FromHtml("#1E2B37");
            var muted = ColorTranslator.FromHtml("#667888");
            var coral = ColorTranslator.FromHtml("#FF7E68");

            Text = "Invoices - " + order.FileName;
            Font = new Font("Segoe UI", 9F);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(820, 520);
            MinimumSize = new Size(640, 420);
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
                Text = rows.Count == 0
                    ? "No invoice has been made for this purchase order yet."
                    : rows.Count + (rows.Count == 1 ? " invoice" : " invoices") + " with items of this purchase order.",
                ForeColor = muted,
                TextAlign = ContentAlignment.MiddleLeft
            };

            grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                GridColor = line,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal
            };
            grid.ColumnHeadersDefaultCellStyle.BackColor = tint;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = blue;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI Semibold", 9F);
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 6, 4, 6);
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            grid.DefaultCellStyle.ForeColor = dark;
            grid.DefaultCellStyle.Padding = new Padding(4, 5, 4, 5);
            grid.DefaultCellStyle.SelectionBackColor = tint;
            grid.DefaultCellStyle.SelectionForeColor = dark;

            grid.Columns.Add("no", "Invoice No.");
            grid.Columns.Add("dc", "DC No.");
            grid.Columns.Add("date", "Date");
            grid.Columns.Add("orders", "Order Ref");
            grid.Columns.Add("total", "Total");
            grid.Columns["total"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            grid.Columns["orders"].DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            foreach (var r in rows)
            {
                grid.Rows.Add(r.InvoiceRefText, r.DcRefText, FormatDate(r.InvoiceDate), r.OrderNos,
                              r.Total.ToString("#,##0.00", CultureInfo.InvariantCulture));
            }
            grid.SelectionChanged += (s, e) => ShowFiles();
            grid.CellDoubleClick += (s, e) => { if (e.RowIndex >= 0) OpenFirstPdf(); };

            files = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                IntegralHeight = false,
                ForeColor = dark
            };
            files.DoubleClick += (s, e) => OpenChosenFile();

            btnOpen = MakeButton("Open PDF", true, coral, blue);
            btnPdf = MakeButton("Make PDFs", false, coral, blue);
            btnFolder = MakeButton("Open folder", false, coral, blue);
            btnOpen.Click += (s, e) => OpenChosenFile();
            btnPdf.Click += (s, e) => MakePdfs();
            btnFolder.Click += (s, e) => OpenFolder();

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 46,
                Padding = new Padding(10, 6, 10, 4),
                BackColor = Color.White
            };
            buttons.Controls.Add(btnOpen);
            buttons.Controls.Add(btnPdf);
            buttons.Controls.Add(btnFolder);

            var filesTitle = new Label
            {
                Dock = DockStyle.Top,
                Height = 26,
                Padding = new Padding(14, 0, 0, 0),
                Text = "Files of the selected invoice (double-click to open)",
                ForeColor = muted,
                TextAlign = ContentAlignment.MiddleLeft
            };
            var filesPanel = new Panel { Dock = DockStyle.Bottom, Height = 150, BackColor = Color.White, Padding = new Padding(10, 0, 10, 0) };
            filesPanel.Controls.Add(files);
            filesPanel.Controls.Add(filesTitle);

            Controls.Add(grid);
            Controls.Add(filesPanel);
            Controls.Add(buttons);
            Controls.Add(note);
            Controls.Add(title);

            if (grid.Rows.Count > 0)
            {
                grid.Rows[0].Selected = true;
            }
            ShowFiles();
        }

        private static Button MakeButton(string text, bool primary, Color coral, Color blue)
        {
            var b = new Button
            {
                Text = text,
                Width = 110,
                Height = 32,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                Font = new Font("Segoe UI Semibold", 9.5F),
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 8, 0)
            };
            if (primary)
            {
                b.FlatAppearance.BorderSize = 0;
                b.BackColor = coral;
                b.ForeColor = Color.White;
            }
            else
            {
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = blue;
                b.BackColor = Color.White;
                b.ForeColor = blue;
            }
            return b;
        }

        private static string FormatDate(string iso)
        {
            DateTime d;
            return DateTime.TryParseExact(iso, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d)
                ? d.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture) : iso;
        }

        private InvoiceListRow Selected()
        {
            if (grid.SelectedRows.Count == 0)
            {
                return null;
            }
            int i = grid.SelectedRows[0].Index;
            return i >= 0 && i < rows.Count ? rows[i] : null;
        }

        private List<string> PdfFiles(InvoiceListRow inv)
        {
            if (inv == null || string.IsNullOrEmpty(inv.Folder) || !Directory.Exists(inv.Folder))
            {
                return new List<string>();
            }
            return Directory.GetFiles(inv.Folder, "*.pdf").OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
        }

        private void ShowFiles()
        {
            var inv = Selected();
            files.Items.Clear();
            var pdfs = PdfFiles(inv);
            foreach (var f in pdfs)
            {
                files.Items.Add(Path.GetFileName(f));
            }
            if (inv != null && pdfs.Count == 0)
            {
                files.Items.Add("(No PDF files yet - use 'Make PDFs')");
            }
            if (files.Items.Count > 0 && pdfs.Count > 0)
            {
                files.SelectedIndex = 0;
            }
            btnOpen.Enabled = pdfs.Count > 0;
            btnPdf.Enabled = inv != null;
            btnFolder.Enabled = inv != null;
        }

        private void OpenFirstPdf()
        {
            if (files.Items.Count > 0 && PdfFiles(Selected()).Count > 0)
            {
                files.SelectedIndex = 0;
                OpenChosenFile();
            }
        }

        private void OpenChosenFile()
        {
            var inv = Selected();
            var pdfs = PdfFiles(inv);
            int i = files.SelectedIndex;
            if (inv == null || pdfs.Count == 0 || i < 0 || i >= pdfs.Count)
            {
                return;
            }
            Launch(pdfs[i]);
        }

        private void OpenFolder()
        {
            var inv = Selected();
            if (inv == null)
            {
                return;
            }
            if (!Directory.Exists(inv.Folder))
            {
                MessageBox.Show(this, "The folder was not found:\n" + inv.Folder, "Invoices", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Launch(inv.Folder);
        }

        private void MakePdfs()
        {
            var inv = Selected();
            if (inv == null)
            {
                return;
            }
            if (!Directory.Exists(inv.Folder))
            {
                MessageBox.Show(this, "The folder was not found:\n" + inv.Folder, "Invoices", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            Cursor = Cursors.WaitCursor;
            btnPdf.Enabled = false;
            try
            {
                InvoiceFiles.ConvertToPdf(inv.Folder);
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                MessageBox.Show(this, "The PDF files could not be made (Microsoft Excel and Word must be installed, and the files must not be open):\n\n" + ex.Message,
                    "Invoices", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
            ShowFiles();
        }

        private void Launch(string path)
        {
            try
            {
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Could not open:\n" + path + "\n\n" + ex.Message, "Invoices", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
