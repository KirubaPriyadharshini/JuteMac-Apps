using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // "Attach a quotation PDF", above the Saved Quotations list: type the quotation number, then drop a PDF (or click to
    // browse). A copy is stored in the quotation folder as "JM-<no> Quotation.pdf" and appears in the list.
    public partial class Form1
    {
        private TextBox tbAttachNo;
        private Panel panelAttachDrop;
        private bool attachDragOver;

        private void BuildAttachPdfPanel()
        {
            var panel = new Panel { Name = "panelAttachPdf", Dock = DockStyle.Top, Height = 180, BackColor = Color.White };

            var title = new Label
            {
                Dock = DockStyle.Top,
                Height = 30,
                Text = "Attach a quotation PDF",
                Font = fontCardTitle,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft
            };
            var noLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                Text = "QUOTATION NO.   (the number after JM-)",
                Font = fontLabel,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.BottomLeft,
                AutoEllipsis = true
            };
            tbAttachNo = new TextBox
            {
                Dock = DockStyle.Top,
                Font = fontInput,
                BorderStyle = BorderStyle.FixedSingle,
                ForeColor = TextDark,
                MaxLength = 30
            };
            tbAttachNo.TextChanged += (s, e) => panelAttachDrop.Invalidate();

            panelAttachDrop = new Panel { Dock = DockStyle.Top, Height = 76, AllowDrop = true, Cursor = Cursors.Hand, BackColor = Color.White };
            panelAttachDrop.Paint += AttachDropPaint;
            panelAttachDrop.Click += (s, e) => BrowseForQuotationPdf();
            panelAttachDrop.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    e.Effect = DragDropEffects.Copy;
                    attachDragOver = true;
                    panelAttachDrop.Invalidate();
                }
            };
            panelAttachDrop.DragLeave += (s, e) => { attachDragOver = false; panelAttachDrop.Invalidate(); };
            panelAttachDrop.DragDrop += (s, e) =>
            {
                attachDragOver = false;
                panelAttachDrop.Invalidate();
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files == null || files.Length == 0)
                {
                    return;
                }
                if (files.Length > 1)
                {
                    MessageBox.Show(this, "Drop one PDF at a time, because every quotation has its own number.", "Attach PDF",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                AttachQuotationPdf(files[0]);
            };

            // top-docked: added bottom-up
            panel.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 10, BackColor = Color.White });
            panel.Controls.Add(panelAttachDrop);
            panel.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.White });
            panel.Controls.Add(tbAttachNo);
            panel.Controls.Add(noLabel);
            panel.Controls.Add(title);

            // the control added last is laid out first, so this ends up at the top of the card, above "Saved Quotations"
            cardList.Controls.Add(panel);
        }

        private void AttachDropPaint(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(1, 1, panelAttachDrop.Width - 3, panelAttachDrop.Height - 3);
            bool ready = tbAttachNo != null && tbAttachNo.Text.Trim().Length > 0;
            var edge = attachDragOver ? Coral : (ready ? BlueColor : CardBorder);
            using (var fill = new SolidBrush(attachDragOver ? Color.FromArgb(255, 238, 234) : (ready ? BlueTint : Color.FromArgb(247, 250, 252))))
            using (var pen = new Pen(edge, 1.5F) { DashStyle = DashStyle.Dash })
            {
                g.FillRectangle(fill, rect);
                g.DrawRectangle(pen, rect);
            }
            var flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak;
            TextRenderer.DrawText(g, ready ? "Drop the PDF here" : "Enter the quotation no. first", fontSection,
                new Rectangle(6, 10, panelAttachDrop.Width - 12, 30), ready ? BlueColor : TextMuted, flags);
            TextRenderer.DrawText(g, ready ? "or click to browse" : "then drop the PDF here", fontSmall,
                new Rectangle(6, 40, panelAttachDrop.Width - 12, 26), TextMuted, flags);
        }

        private void BrowseForQuotationPdf()
        {
            if (tbAttachNo.Text.Trim().Length == 0)
            {
                MessageBox.Show(this, "Enter the quotation number first.", "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbAttachNo.Focus();
                return;
            }
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Choose the quotation PDF";
                dialog.Filter = "PDF files (*.pdf)|*.pdf";
                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    AttachQuotationPdf(dialog.FileName);
                }
            }
        }

        // Stores a copy of the PDF as "JM-<no> Quotation.pdf" in the quotation folder and selects it in the list.
        private void AttachQuotationPdf(string source)
        {
            var no = tbAttachNo.Text.Trim();
            if (no.Length == 0)
            {
                MessageBox.Show(this, "Enter the quotation number first, then drop the PDF.", "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tbAttachNo.Focus();
                return;
            }
            if (no.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                MessageBox.Show(this, "The Quotation No. cannot contain any of these characters:  \\ / : * ? \" < > |", "Attach PDF",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                tbAttachNo.Focus();
                return;
            }
            if (!File.Exists(source))
            {
                MessageBox.Show(this, "This file was not found:\n" + source, "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!string.Equals(Path.GetExtension(source), ".pdf", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(this, "Only a PDF file can be attached.", "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // the quotation number is unique: a quotation made in the app (.docx) or an attached PDF already has it
            var target = Path.Combine(QuotationFolder, "JM-" + no + " Quotation.pdf");
            var word = Path.Combine(QuotationFolder, "JM-" + no + " Quotation.docx");
            if (File.Exists(word) || File.Exists(target))
            {
                MessageBox.Show(this, "Quotation No. " + no + " already exists in the quotation folder. Quotation numbers must be unique.\n\n" +
                    "Enter a different number.", "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                tbAttachNo.Focus();
                return;
            }

            try
            {
                Directory.CreateDirectory(QuotationFolder);
                File.Copy(source, target, false);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The file could not be stored:\n\n" + ex.Message, "Attach PDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            tbAttachNo.Clear();
            // show the new file in the list and select it (preview only: nothing is loaded into the form)
            skipFormLoad = true;
            try
            {
                LoadQuotationList(target);
            }
            finally
            {
                skipFormLoad = false;
            }
        }

        // The saved quotations by file name, highest number first: JM-100, JM-99 ... JM-2, JM-1 (not JM-99 before JM-100).
        private class QuotationNameComparer : IComparer<string>
        {
            public int Compare(string a, string b)
            {
                long x, y;
                bool numericA = long.TryParse(QuotationNoFromName(a), NumberStyles.None, CultureInfo.InvariantCulture, out x);
                bool numericB = long.TryParse(QuotationNoFromName(b), NumberStyles.None, CultureInfo.InvariantCulture, out y);
                if (numericA && numericB)
                {
                    int byNumber = x.CompareTo(y);
                    if (byNumber != 0)
                    {
                        return byNumber;
                    }
                }
                else if (numericA != numericB)
                {
                    return numericA ? 1 : -1;       // numbers rank above other names, so they come first when sorted downwards
                }
                return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
            }
        }
    }
}