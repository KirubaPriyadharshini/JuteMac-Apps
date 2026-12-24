using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using XWN = Xceed.Words.NET;
//using PdfSharp.Drawing;
//using PdfSharp.Fonts;
//using PdfSharp.Pdf;
//using PdfSharp;
using System.Xml.Linq;
using MOIW = Microsoft.Office.Interop.Word;

namespace JuteMac_Apps
{
    public partial class Form1 : Form
    {
        private static readonly string QuotationFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Quotation");

        CultureInfo indianCulture = new CultureInfo("hi-IN");
        private bool updatingTotals = false;

        // Word file currently being edited. null means a brand-new quotation is being created.
        private string editingPath = null;

        // The quotation currently shown in the form / preview.
        private QuotationFile currentFile = null;

        // Snapshot of the form as last loaded or saved, used to detect unsaved changes.
        private string savedSnapshot = "";

        // Set while the list selection is changed by code, not by the user.
        private bool ignoreSelectionEvents = false;
        private bool skipFormLoad = false;

        // Total shown in the dashboard cards (kept in step with the grid).
        private double lastGrandTotal = 0;

        // The Spare List page (built in code, see SpareListView.cs).
        private SpareListView spareListView;

        // One entry in the "Saved Quotations" list.
        private class QuotationFile
        {
            public string Name { get; set; }
            public string FullPath { get; set; }
            public DateTime Modified { get; set; }

            // A PDF attached with the "Attach PDF" button: there is no Word file behind it, so nothing can be loaded into the form.
            public bool IsPdfOnly
            {
                get { return string.Equals(Path.GetExtension(FullPath), ".pdf", StringComparison.OrdinalIgnoreCase); }
            }
            public override string ToString() { return Name; }
        }

        public Form1()
        {
            InitializeComponent();
            ApplyTheme();
            BuildSpareSearchButton();
            BuildAttachPdfPanel();

            spareListView = new SpareListView { Dock = DockStyle.Fill, Visible = false };
            panelContent.Controls.Add(spareListView);
            BuildSpareSubMenu();
            BuildContactsPage();
            BuildPurchaseOrderPage();
            ArrangeSidebar();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            ShowQuotationView();
            LoadQuotationList(null);
            savedSnapshot = GetFormSnapshot();
        }

        // ------------------------------------------------------------------
        // Menu
        // ------------------------------------------------------------------

        private void ShowQuotationView()
        {
            panelProcurementView.Visible = false;
            spareListView.Visible = false;
            HideExtraViews();
            CollapseSpareMenu();
            panelQuotationView.Visible = true;
            SetActiveNav(btnNavQuotation);
            lblPageTitle.Text = "Quotations";
            lblPageSubtitle.Text = "Create, edit and preview customer quotations";
        }

        private void ShowProcurementView()
        {
            panelQuotationView.Visible = false;
            spareListView.Visible = false;
            HideExtraViews();
            CollapseSpareMenu();
            panelProcurementView.Visible = true;
            SetActiveNav(btnNavProcurement);
            lblPageTitle.Text = "Procurement";
            lblPageSubtitle.Text = "Coming soon";
        }

        private void btnNavSpareList_Click(object sender, EventArgs e)
        {
            ShowSpareListView();
        }

        private void btnNavQuotation_Click(object sender, EventArgs e)
        {
            ShowQuotationView();
        }

        private void btnNavProcurement_Click(object sender, EventArgs e)
        {
            ShowProcurementView();
        }

        // ------------------------------------------------------------------
        // Saved quotations list and preview
        // ------------------------------------------------------------------

        // Fills the list with the "JM-xx Quotation" Word files (and attached PDFs) in the quotation folder,
        // by file name, highest number first. If selectPath is given, that file is selected afterwards.
        private void LoadQuotationList(string selectPath)
        {
            lstQuotations.BeginUpdate();
            try
            {
                lstQuotations.Items.Clear();

                if (!Directory.Exists(QuotationFolder))
                {
                    lblPreviewStatus.Text = "Folder not found: " + QuotationFolder;
                    return;
                }

                var folder = new DirectoryInfo(QuotationFolder);
                var wordFiles = folder
                    .GetFiles("JM-* Quotation.docx")
                    .Where(f => !f.Name.StartsWith("~$"))   // skip Word's temporary lock files
                    .ToList();

                // PDFs attached with "Attach PDF" have no Word file; the PDF saved next to a Word file is not listed twice
                var wordNames = new HashSet<string>(wordFiles.Select(f => Path.GetFileNameWithoutExtension(f.Name)), StringComparer.OrdinalIgnoreCase);
                var attachedPdfs = folder
                    .GetFiles("JM-* Quotation.pdf")
                    .Where(f => !wordNames.Contains(Path.GetFileNameWithoutExtension(f.Name)));

                var files = wordFiles.Concat(attachedPdfs)
                    .OrderByDescending(f => Path.GetFileNameWithoutExtension(f.Name), new QuotationNameComparer());

                QuotationFile toSelect = null;
                foreach (var f in files)
                {
                    var item = new QuotationFile
                    {
                        Name = Path.GetFileNameWithoutExtension(f.Name),
                        FullPath = f.FullName,
                        Modified = f.LastWriteTime
                    };
                    lstQuotations.Items.Add(item);
                    if (selectPath != null && string.Equals(f.FullName, selectPath, StringComparison.OrdinalIgnoreCase))
                    {
                        toSelect = item;
                    }
                }

                if (toSelect != null)
                {
                    lstQuotations.SelectedItem = toSelect;
                }
            }
            catch (Exception ex)
            {
                lblPreviewStatus.Text = "Could not read the quotation folder: " + ex.Message;
            }
            finally
            {
                lstQuotations.EndUpdate();
                UpdateKpis();
            }
        }

        private void btRefresh_Click(object sender, EventArgs e)
        {
            // Re-select the same file for the preview only; do not reload (and lose) what is on the form.
            skipFormLoad = true;
            try
            {
                LoadQuotationList(currentFile?.FullPath);
            }
            finally
            {
                skipFormLoad = false;
            }
        }

        private async void lstQuotations_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (ignoreSelectionEvents)
            {
                return;
            }

            var selected = lstQuotations.SelectedItem as QuotationFile;
            if (selected == null)
            {
                currentFile = null;
                btOpenDoc.Enabled = false;
                btOpenDoc.Text = "Open in Word";
                lblPreviewStatus.Text = "Preview";
                await ClearPreviewAsync();
                return;
            }

            btOpenDoc.Text = selected.IsPdfOnly ? "Open PDF" : "Open in Word";
            if (selected.IsPdfOnly)
            {
                // an attached PDF: only shown in the preview, the form keeps what is on it
                btOpenDoc.Enabled = true;
                await ShowPreviewAsync(selected);
                return;
            }

            if (!skipFormLoad)
            {
                // Protect anything typed in that has not been saved yet.
                if (FormHasUnsavedChanges())
                {
                    var answer = MessageBox.Show(
                        "The form has changes that have not been saved.\n\nLoad the selected quotation and discard them?",
                        "Unsaved changes", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                    if (answer != DialogResult.Yes)
                    {
                        // Put the selection back on the quotation that is still on the form.
                        ignoreSelectionEvents = true;
                        try
                        {
                            if (currentFile != null && lstQuotations.Items.Contains(currentFile))
                            {
                                lstQuotations.SelectedItem = currentFile;
                            }
                            else
                            {
                                lstQuotations.ClearSelected();
                            }
                        }
                        finally
                        {
                            ignoreSelectionEvents = false;
                        }
                        return;
                    }
                }

                LoadQuotationIntoForm(selected);
            }

            currentFile = selected;
            btOpenDoc.Enabled = true;
            await ShowPreviewAsync(selected);
        }

        // The preview shows the PDF that is saved next to each Word file when a quotation is created.
        private async System.Threading.Tasks.Task ShowPreviewAsync(QuotationFile file)
        {
            try
            {
                await webViewPreview.EnsureCoreWebView2Async(null);

                var pdfPath = Path.ChangeExtension(file.FullPath, ".pdf");
                if (!File.Exists(pdfPath))
                {
                    webViewPreview.CoreWebView2.Navigate("about:blank");
                    lblPreviewStatus.Text = file.Name + " - no PDF found. Use 'Open in Word' to view it.";
                    return;
                }

                lblPreviewStatus.Text = file.Name;
                webViewPreview.CoreWebView2.Navigate(new Uri(pdfPath).AbsoluteUri);
            }
            catch (Exception ex)
            {
                lblPreviewStatus.Text = "Preview unavailable (is the WebView2 runtime installed?): " + ex.Message;
            }
        }

        // Blanks the preview so the viewer lets go of the PDF file
        // (otherwise re-creating a quotation that is being previewed could fail).
        private async System.Threading.Tasks.Task ClearPreviewAsync()
        {
            try
            {
                if (webViewPreview.CoreWebView2 == null)
                {
                    return;
                }
                webViewPreview.CoreWebView2.Navigate("about:blank");
                await System.Threading.Tasks.Task.Delay(300);
            }
            catch
            {
                // Nothing to clear if the viewer is not available.
            }
        }

        private void btOpenDoc_Click(object sender, EventArgs e)
        {
            var selected = lstQuotations.SelectedItem as QuotationFile;
            if (selected == null)
            {
                MessageBox.Show("Please select a quotation from the list first.", "Open", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!File.Exists(selected.FullPath))
            {
                MessageBox.Show("This file no longer exists. The list will be refreshed.", "Open", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                LoadQuotationList(null);
                return;
            }
            try
            {
                Process.Start(new ProcessStartInfo(selected.FullPath) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open the file: " + ex.Message, "Open", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ------------------------------------------------------------------
        // Loading an existing quotation into the form (edit mode)
        // ------------------------------------------------------------------

        private const string FilePrefix = "JM-";
        private const string FileSuffix = " Quotation";

        // "JM-123 Quotation" -> "123". The quotation number is the primary key and lives in the file name.
        private static string QuotationNoFromName(string fileNameWithoutExtension)
        {
            if (fileNameWithoutExtension.StartsWith(FilePrefix, StringComparison.OrdinalIgnoreCase)
                && fileNameWithoutExtension.EndsWith(FileSuffix, StringComparison.OrdinalIgnoreCase)
                && fileNameWithoutExtension.Length > FilePrefix.Length + FileSuffix.Length)
            {
                return fileNameWithoutExtension.Substring(FilePrefix.Length,
                    fileNameWithoutExtension.Length - FilePrefix.Length - FileSuffix.Length);
            }
            return fileNameWithoutExtension;
        }

        private static string GetProp(XWN.DocX doc, string name)
        {
            if (doc.CustomProperties != null && doc.CustomProperties.ContainsKey(name))
            {
                return Convert.ToString(doc.CustomProperties[name].Value);
            }
            return null;
        }

        private static string CellText(XWN.Cell cell)
        {
            return string.Join("\n", cell.Paragraphs.Select(p => p.Text)).Trim();
        }

        private static bool TryParseStoredDate(string text, out DateTime date)
        {
            return DateTime.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out date);
        }

        // Reads the saved Word file and fills the form with its data. The form is then in edit mode.
        private bool LoadQuotationIntoForm(QuotationFile file)
        {
            try
            {
                string indentNo = "";
                string toName = "";
                DateTime quotationDate = DateTime.Today;
                DateTime indentDate = DateTime.Today;
                bool hasDetails = false;
                var items = new List<string[]>();

                // Open with sharing so a file that is also open in Word can still be read.
                using (var fs = new FileStream(file.FullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var doc = XWN.DocX.Load(fs))
                {
                    hasDetails = doc.CustomProperties != null && doc.CustomProperties.ContainsKey("QuotationNo");
                    indentNo = GetProp(doc, "IndentNo") ?? "";
                    toName = GetProp(doc, "To") ?? "";

                    DateTime parsed;
                    var qd = GetProp(doc, "QuotationDate");
                    if (qd != null && TryParseStoredDate(qd, out parsed))
                    {
                        quotationDate = parsed;
                    }
                    var id = GetProp(doc, "IndentDate");
                    if (id != null && TryParseStoredDate(id, out parsed))
                    {
                        indentDate = parsed;
                    }

                    if (doc.Tables.Count > 0)
                    {
                        var table = doc.Tables[0];
                        // Item rows start with a serial number; the header and total rows do not.
                        for (int r = 1; r < table.Rows.Count; r++)
                        {
                            var cells = table.Rows[r].Cells;
                            if (cells.Count < 6)
                            {
                                continue;
                            }
                            var vals = new string[6];
                            for (int c = 0; c < 6; c++)
                            {
                                vals[c] = CellText(cells[c]);
                            }
                            int serial;
                            if (int.TryParse(vals[0], out serial))
                            {
                                items.Add(vals);
                            }
                        }
                    }
                }

                ResetForm();

                tbQuotation.Text = QuotationNoFromName(file.Name);
                tbIndentNo.Text = indentNo;
                tbName.Text = toName;
                dtpQuotation.Value = quotationDate;
                dtpIndentDate.Value = indentDate;

                int number = 1;
                foreach (var v in items)
                {
                    dgvQuotation.Rows.Add(number, v[1], v[2], v[3], v[4], v[5]);
                    number++;
                }
                UpdateTotals();

                EnterEditMode(file.FullPath);
                savedSnapshot = GetFormSnapshot();

                if (!hasDetails)
                {
                    MessageBox.Show(
                        "This quotation was created before its header details were stored inside the file.\n\n" +
                        "The items have been loaded. Please re-enter the Indent No., Indent Date, Quotation Date and 'To' " +
                        "before updating it.",
                        "Older quotation", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read the quotation: " + ex.Message, "Load", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        private void EnterEditMode(string path)
        {
            editingPath = path;
            tbQuotation.ReadOnly = true;     // the quotation number is the primary key and cannot change
            tbQuotation.BackColor = LockedBack;
            btCreate.Text = "Update";
            tabQuotation.Text = "Edit Quotation";
            UpdateKpis();
        }

        // Clears the form and goes back to creating a new quotation.
        private void ResetForm()
        {
            dgvQuotation.Rows.Clear();
            tbQuotation.ResetText();
            tbIndentNo.ResetText();
            tbName.ResetText();
            tbItemCode.ResetText();
            rtbDesc.ResetText();
            tbQuantity.ResetText();
            tbRate.ResetText();
            dtpQuotation.Value = DateTime.Today;
            dtpIndentDate.Value = DateTime.Today;
            UpdateTotals();

            editingPath = null;
            tbQuotation.ReadOnly = false;
            tbQuotation.BackColor = Color.White;
            btCreate.Text = "Create";
            tabQuotation.Text = "Create new Quotation";
            UpdateKpis();
            savedSnapshot = GetFormSnapshot();
        }

        // Refreshes the four summary cards at the top of the dashboard.
        private void UpdateKpis()
        {
            lblKpi1Value.Text = lstQuotations.Items.Count.ToString();
            lblKpi2Value.Text = dgvQuotation.Rows.Count.ToString();
            lblKpi3Value.Text = "Rs. " + lastGrandTotal.ToString("N2", indianCulture);
            lblKpi4Value.Text = editingPath == null
                ? "New quotation"
                : "Editing JM-" + QuotationNoFromName(Path.GetFileNameWithoutExtension(editingPath));
        }

        // Text summary of everything on the form, used to tell whether anything changed since the last load/save.
        private string GetFormSnapshot()
        {
            var sb = new StringBuilder();
            sb.Append(tbQuotation.Text).Append('|')
              .Append(dtpQuotation.Value.Date.ToString("yyyyMMdd")).Append('|')
              .Append(tbIndentNo.Text).Append('|')
              .Append(dtpIndentDate.Value.Date.ToString("yyyyMMdd")).Append('|')
              .Append(tbName.Text).Append('|')
              .Append(tbItemCode.Text).Append('|')
              .Append(rtbDesc.Text).Append('|')
              .Append(tbQuantity.Text).Append('|')
              .Append(tbRate.Text).Append('\n');
            foreach (DataGridViewRow row in dgvQuotation.Rows)
            {
                for (int c = 0; c < 6; c++)
                {
                    sb.Append(Convert.ToString(row.Cells[c].Value)).Append('\t');
                }
                sb.Append('\n');
            }
            return sb.ToString();
        }

        private bool FormHasUnsavedChanges()
        {
            return GetFormSnapshot() != savedSnapshot;
        }

        private async void btNew_Click(object sender, EventArgs e)
        {
            if (FormHasUnsavedChanges())
            {
                var answer = MessageBox.Show(
                    "The form has changes that have not been saved.\n\nStart a new quotation and discard them?",
                    "Unsaved changes", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                if (answer != DialogResult.Yes)
                {
                    return;
                }
            }

            ResetForm();
            currentFile = null;

            ignoreSelectionEvents = true;
            try
            {
                lstQuotations.ClearSelected();
            }
            finally
            {
                ignoreSelectionEvents = false;
            }

            btOpenDoc.Enabled = false;
            lblPreviewStatus.Text = "Preview";
            tbQuotation.Focus();
            await ClearPreviewAsync();
        }

        // ------------------------------------------------------------------
        // Create / update quotation
        // ------------------------------------------------------------------

        // Shows a validation message and puts the cursor in the offending control.
        private bool Fail(string message, Control focusTarget)
        {
            MessageBox.Show(message, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            focusTarget?.Focus();
            return false;
        }

        // Reads a grid cell that holds a formatted number such as "12,34,567.50".
        // Parsing with the same culture used for formatting avoids format errors
        // for amounts in the thousands and above. Empty or invalid cells count as 0.
        private double ParseAmount(object cellValue)
        {
            var text = Convert.ToString(cellValue);
            if (string.IsNullOrWhiteSpace(text))
            {
                return 0;
            }
            if (double.TryParse(text, NumberStyles.Any, indianCulture, out double result))
            {
                return result;
            }
            return 0;
        }

        // Recalculates every row total and the grand total. Used by all three grid events.
        private void UpdateTotals()
        {
            // Writing to a cell raises CellValueChanged again, so guard against re-entry.
            if (updatingTotals)
            {
                return;
            }
            updatingTotals = true;
            try
            {
                double grandTotal = 0;
                foreach (DataGridViewRow item in dgvQuotation.Rows)
                {
                    var qty = ParseAmount(item.Cells[3].Value);
                    var rate = ParseAmount(item.Cells[4].Value);
                    var rowTotal = qty * rate;
                    item.Cells[5].Value = rowTotal.ToString("N2", indianCulture);
                    grandTotal += rowTotal;
                }
                lblGrandTotal.Text = "Total price is Rs. " + grandTotal.ToString("N2", indianCulture);
                lastGrandTotal = grandTotal;
                UpdateKpis();
            }
            finally
            {
                updatingTotals = false;
            }
        }

        // True if a row with the same description (ignoring case and extra spaces) is already in the grid.
        private bool DescriptionExists(string description)
        {
            var wanted = description.Trim();
            foreach (DataGridViewRow row in dgvQuotation.Rows)
            {
                var existing = Convert.ToString(row.Cells[2].Value);
                if (string.Equals(existing?.Trim(), wanted, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        // True if a row with the same item code (ignoring case and extra spaces) is already in the grid.
        private bool ItemCodeExists(string itemCode)
        {
            var wanted = itemCode.Trim();
            foreach (DataGridViewRow row in dgvQuotation.Rows)
            {
                var existing = Convert.ToString(row.Cells[1].Value);
                if (string.Equals(existing?.Trim(), wanted, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private void btAdd_Click(object sender, EventArgs e)
        {
            // ---- Null / empty checks ----
            if (string.IsNullOrWhiteSpace(tbItemCode.Text))
            {
                Fail("Please enter the Item Code.", tbItemCode);
                return;
            }
            if (string.IsNullOrWhiteSpace(rtbDesc.Text))
            {
                Fail("Please enter the Description.", rtbDesc);
                return;
            }
            if (string.IsNullOrWhiteSpace(tbQuantity.Text))
            {
                Fail("Please enter the Quantity.", tbQuantity);
                return;
            }
            if (string.IsNullOrWhiteSpace(tbRate.Text))
            {
                Fail("Please enter the Rate per piece.", tbRate);
                return;
            }

            // ---- Numeric checks ----
            if (!int.TryParse(tbQuantity.Text.Trim(), out int qty) || qty <= 0)
            {
                Fail("Quantity must be a whole number greater than zero.", tbQuantity);
                return;
            }
            if (!double.TryParse(tbRate.Text.Trim(), out double rate) || rate <= 0)
            {
                Fail("Rate per piece must be a number greater than zero.", tbRate);
                return;
            }

            // ---- Duplicate item code check ----
            if (ItemCodeExists(tbItemCode.Text))
            {
                Fail("This item code is already in the list. Please enter a different item code.", tbItemCode);
                return;
            }

            // ---- Duplicate description check ----
            if (DescriptionExists(rtbDesc.Text))
            {
                Fail("This description is already in the list. Please enter a different description.", rtbDesc);
                return;
            }

            var rowNo = dgvQuotation.Rows.Count + 1;
            var totalPrice = rate * qty;
            dgvQuotation.Rows.Add(rowNo, tbItemCode.Text.Trim(), rtbDesc.Text.Trim(), qty.ToString(), rate.ToString("N2", indianCulture), totalPrice.ToString("N2", indianCulture));
            tbItemCode.ResetText();
            rtbDesc.ResetText();
            tbRate.ResetText();
            tbQuantity.ResetText();
            tbItemCode.Focus();
        }

        private void dgvQuotation_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            UpdateTotals();
        }

        private void dgvQuotation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            UpdateTotals();
        }

        private void dgvQuotation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            UpdateTotals();
        }

        private async void btCreate_Click(object sender, EventArgs e)
        {
            // ---- Null / empty checks ----
            if (string.IsNullOrWhiteSpace(tbQuotation.Text))
            {
                Fail("Please enter the Quotation No.", tbQuotation);
                return;
            }
            if (string.IsNullOrWhiteSpace(tbIndentNo.Text))
            {
                Fail("Please enter the Indent No.", tbIndentNo);
                return;
            }
            if (string.IsNullOrWhiteSpace(tbName.Text))
            {
                Fail("Please enter the customer name in the 'To' field.", tbName);
                return;
            }
            if (dgvQuotation.Rows.Count == 0)
            {
                Fail("Please add at least one item before creating the quotation.", tbItemCode);
                return;
            }

            var QuotationNo = tbQuotation.Text.Trim();
            if (QuotationNo.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            {
                Fail("The Quotation No. cannot contain any of these characters:  \\ / : * ? \" < > |", tbQuotation);
                return;
            }

            var QuotationDate = dtpQuotation.Text;
            var IndentDate = dtpIndentDate.Text;
            var IndentNo = tbIndentNo.Text.Trim();
            var To = tbName.Text.Trim();
            var TemplateFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Quotation", "Spare Quotation.docx");
            var destFilename = Path.Combine(QuotationFolder, $"JM-{QuotationNo} Quotation.docx");
            var destPdf = Path.ChangeExtension(destFilename, ".pdf");

            bool editing = editingPath != null;
            bool alreadyExists = File.Exists(destFilename);

            // ---- Quotation No. is the primary key ----
            if (!editing && (alreadyExists || File.Exists(destPdf)))
            {
                Fail("Quotation No. " + QuotationNo + " already exists. Quotation numbers must be unique.\n\n" +
                     "Select it in the list on the left to edit it, or enter a different number.", tbQuotation);
                return;
            }

            // ---- Confirm before changing an existing file ----
            if (editing && alreadyExists)
            {
                var answer = MessageBox.Show(
                    "You are about to modify the existing quotation \"JM-" + QuotationNo + " Quotation\".\n\n" +
                    "The saved Word file and its PDF will be overwritten with the details on this form.\n\n" +
                    "Do you want to continue?",
                    "Confirm update", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (answer != DialogResult.Yes)
                {
                    return;
                }
            }

            if (!File.Exists(TemplateFile))
            {
                MessageBox.Show("Template file not found:\n" + TemplateFile, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // Release the PDF in the preview pane so an existing quotation can be overwritten.
            await ClearPreviewAsync();

            // Build into temporary files first so a failure never damages an existing quotation.
            var tempDocx = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
            var tempPdf = Path.ChangeExtension(tempDocx, ".pdf");
            XWN.DocX nDoc = null;
            bool saved = false;

            try
            {
                nDoc = XWN.DocX.Create(TemplateFile);
                nDoc.ApplyTemplate(TemplateFile);

                foreach (var item in nDoc.Paragraphs)
                {
                    if (item.Text.Trim().Contains("#QUOTA"))
                    {
                        item.ReplaceText("#QUOTA", QuotationNo);
                    }
                    else if (item.Text.Trim().Contains("#DATE"))
                    {
                        item.ReplaceText("#DATE", QuotationDate);
                    }
                    else if (item.Text.Trim().Contains("#INDENTNO"))
                    {
                        item.ReplaceText("#INDENTNO", IndentNo);
                    }
                    else if (item.Text.Trim().Contains("#INDENTDATE"))
                    {
                        item.ReplaceText("#INDENTDATE", IndentDate);
                    }
                    else if (item.Text.Trim().Contains("#NAME"))
                    {
                        item.ReplaceText("#NAME", To);
                    }
                }
                var table = nDoc.Tables[0];
                var rowNumber = 1;
                foreach (DataGridViewRow item in dgvQuotation.Rows)
                {
                    table.InsertRow(rowNumber);

                    // Cell values can be null, so fall back to an empty string.
                    for (int c = 0; c < 6; c++)
                    {
                        table.Rows[rowNumber].Cells[c].Paragraphs[0].Append(Convert.ToString(item.Cells[c].Value) ?? "");
                    }
                    rowNumber++;
                }
                table.RemoveRow(rowNumber);
                table.Rows[rowNumber].Cells[5].Paragraphs[0].Append(lblGrandTotal.Text.Replace("Total price is Rs. ", ""));

                // Store the header details inside the file so the quotation can be loaded back into the form later.
                nDoc.AddCustomProperty(new XWN.CustomProperty("QuotationNo", QuotationNo));
                nDoc.AddCustomProperty(new XWN.CustomProperty("QuotationDate", dtpQuotation.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
                nDoc.AddCustomProperty(new XWN.CustomProperty("IndentNo", IndentNo));
                nDoc.AddCustomProperty(new XWN.CustomProperty("IndentDate", dtpIndentDate.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
                nDoc.AddCustomProperty(new XWN.CustomProperty("To", To));

                nDoc.SaveAs(tempDocx);
                File.Copy(tempDocx, destFilename, true);
                saved = true;
                string pdfProblem = null;
                try
                {
                    MOIW.Application wordApp = new MOIW.Application { Visible = false };
                    MOIW.Document doc = wordApp.Documents.Open(destFilename);
                    string outputPath = destPdf;
                    doc.ExportAsFixedFormat(outputPath, MOIW.WdExportFormat.wdExportFormatPDF);
                    doc.Close();
                    wordApp.Quit();
                }
                catch (Exception pdfEx)
                {
                    pdfProblem = pdfEx.Message;
                    try
                    {
                        // Do not leave an out-of-date PDF next to the updated Word file.
                        if (File.Exists(destPdf))
                        {
                            File.Delete(destPdf);
                        }
                    }
                    catch
                    {
                    }
                }

                if (pdfProblem != null)
                {
                    MessageBox.Show("The Word file was saved, but the PDF could not be created:\n" + pdfProblem,
                        "PDF", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    MessageBox.Show(editing ? "Quotation updated" : "Completed");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error occured: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (saved)
            {
                // The quotation now exists, so further changes are edits to this file.
                EnterEditMode(destFilename);
                savedSnapshot = GetFormSnapshot();

                // Show it in the list and preview it, without reloading the form.
                skipFormLoad = true;
                try
                {
                    LoadQuotationList(destFilename);
                }
                finally
                {
                    skipFormLoad = false;
                }
            }
        }
    }
}