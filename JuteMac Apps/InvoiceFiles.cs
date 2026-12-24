using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.CompilerServices;
using Excel = Microsoft.Office.Interop.Excel;
using MOIW = Microsoft.Office.Interop.Word;
using XWN = Xceed.Words.NET;

namespace JuteMac_Apps
{
    // Makes the invoice and the delivery challan (Excel) and the packing list (Word) from the templates,
    // and turns them into PDF files when asked.
    //
    // Placeholders in the templates (anything starting with #):
    //   #INV #DC #DATE #ORDERNOS #PACKING #LRNO #VEHICLENO #PERMITNO #TransporterName #AMOUNTWORDS
    //   #ClientGST #ClientOfficeAddress #ClientMillAddress
    // The table named InvoiceDetails of the two Excel templates is filled row by row (rows are added when needed).
    public static class InvoiceFiles
    {
        public static readonly string RootFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Invoice");
        public static readonly string InvoiceTemplate = Path.Combine(RootFolder, "Template-Invoice.xlsx");
        public static readonly string DcTemplate = Path.Combine(RootFolder, "Template-DC.xlsx");
        public static readonly string PackingTemplate = Path.Combine(RootFolder, "Template-Packing List.docx");

        // <application folder>\Invoice\26-27\007: a folder for the financial year of the invoice date, and in it one folder per invoice.
        public static string FolderFor(Invoice inv)
        {
            return Path.Combine(RootFolder, inv.FinYear, inv.InvoiceNoText);
        }

        public static string FolderFor(string finYear, string invoiceNoText)
        {
            return Path.Combine(RootFolder, finYear, invoiceNoText);
        }

        // true when the text of a cell or text box has something to replace (#... or yy1 / yy2)
        private static bool HasToken(string text)
        {
            return text.IndexOf('#') >= 0 || text.IndexOf("yy1", StringComparison.Ordinal) >= 0 || text.IndexOf("yy2", StringComparison.Ordinal) >= 0;
        }

        // E-way slip and LR document of an invoice: stored in the folder of the invoice, as "E-Way Slip 007.pdf", "LR Document 007.pdf"
        public const string EwayName = "E-Way Slip";
        public const string LrName = "LR Document";

        public static string FindDocument(string folder, string kind)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
            {
                return null;
            }
            return Directory.GetFiles(folder, kind + "*")
                .Where(f => !Path.GetFileName(f).StartsWith("~$"))
                .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault(f => !string.Equals(Path.GetExtension(f), ".tmp", StringComparison.OrdinalIgnoreCase));
        }

        // Copies the file into the folder (an earlier file of the same kind is replaced). Returns the new path.
        public static string AttachDocument(string folder, string kind, string invoiceNoText, string source)
        {
            string old = FindDocument(folder, kind);
            string target = Path.Combine(folder, kind + " " + invoiceNoText + Path.GetExtension(source));
            File.Copy(source, target, true);
            if (old != null && !string.Equals(old, target, StringComparison.OrdinalIgnoreCase))
            {
                File.Delete(old);
            }
            return target;
        }

        // The signed, sealed and scanned copy replaces the PDF that was made from the Excel / Word file (the Excel / Word file stays).
        // The scan gets the name of that PDF and is marked read-only, so "Make PDFs" does not make it again.
        public const string SignedInvoice = "Invoice";
        public const string SignedDc = "DC";
        public const string SignedPacking = "Packing List";

        public static string SignedPdfPath(string folder, string kind, string numberText)
        {
            return Path.Combine(folder, kind + " " + numberText + ".pdf");
        }

        // A signed scan that is not a PDF (a photo, a Word file...) is kept next to the files as "Invoice 007 (signed).jpg".
        public static string SignedOtherFile(string folder, string kind, string numberText)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return null;
            return Directory.GetFiles(folder, kind + " " + numberText + " (signed)*.*").OrderBy(f => f, StringComparer.OrdinalIgnoreCase).FirstOrDefault();
        }

        public static bool IsSigned(string folder, string kind, string numberText)
        {
            if (string.IsNullOrEmpty(folder)) return false;
            string path = SignedPdfPath(folder, kind, numberText);
            return (File.Exists(path) && (File.GetAttributes(path) & FileAttributes.ReadOnly) != 0) || SignedOtherFile(folder, kind, numberText) != null ||
                   SignedNumberedPdfs(folder, kind, numberText).Count > 0;
        }

        // Several signed PDFs of one document: "Invoice 007_1.pdf", "Invoice 007_2.pdf" ... (read-only like the single one).
        public static List<string> SignedNumberedPdfs(string folder, string kind, string numberText)
        {
            var list = new List<string>();
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return list;
            foreach (var f in Directory.GetFiles(folder, kind + " " + numberText + "_*.pdf"))
            {
                if ((File.GetAttributes(f) & FileAttributes.ReadOnly) != 0) list.Add(f);
            }
            return list;
        }

        private static void DeleteFile(string path)
        {
            File.SetAttributes(path, FileAttributes.Normal);
            File.Delete(path);
        }

        // Several signed files for one document (invoice, DC or packing list). One file keeps the plain name; with more
        // than one the names get _1, _2 ... A new upload replaces the files uploaded before for that document.
        public static List<string> AttachSignedFiles(string folder, string kind, string numberText, IList<string> sources)
        {
            var made = new List<string>();
            if (sources == null || sources.Count == 0) return made;
            if (sources.Count == 1)
            {
                foreach (var f in SignedNumberedPdfs(folder, kind, numberText)) DeleteFile(f);
                made.Add(AttachSigned(folder, kind, numberText, sources[0]));
                return made;
            }
            Directory.CreateDirectory(folder);
            foreach (var f in SignedNumberedPdfs(folder, kind, numberText)) DeleteFile(f);
            string old;
            while ((old = SignedOtherFile(folder, kind, numberText)) != null) DeleteFile(old);
            string plain = SignedPdfPath(folder, kind, numberText);
            if (File.Exists(plain) && (File.GetAttributes(plain) & FileAttributes.ReadOnly) != 0) DeleteFile(plain);   // an earlier single signed scan
            for (int i = 0; i < sources.Count; i++)
            {
                string ext = Path.GetExtension(sources[i]);
                bool pdf = string.Equals(ext, ".pdf", StringComparison.OrdinalIgnoreCase);
                string target = pdf
                    ? Path.Combine(folder, kind + " " + numberText + "_" + (i + 1) + ".pdf")
                    : Path.Combine(folder, kind + " " + numberText + " (signed)_" + (i + 1) + ext);
                File.Copy(sources[i], target, true);
                if (pdf) File.SetAttributes(target, FileAttributes.ReadOnly);
                made.Add(target);
            }
            return made;
        }

        // E-way slip / LR: one file keeps the plain name, several get _1, _2 ... Replaces the earlier files of that kind.
        public static List<string> AttachDocuments(string folder, string kind, string invoiceNoText, IList<string> sources)
        {
            var made = new List<string>();
            if (sources == null || sources.Count == 0) return made;
            Directory.CreateDirectory(folder);
            foreach (var f in Directory.GetFiles(folder, kind + "*"))
            {
                if (Path.GetFileName(f).StartsWith("~$")) continue;
                DeleteFile(f);
            }
            for (int i = 0; i < sources.Count; i++)
            {
                string suffix = sources.Count == 1 ? "" : "_" + (i + 1);
                string target = Path.Combine(folder, kind + " " + invoiceNoText + suffix + Path.GetExtension(sources[i]));
                File.Copy(sources[i], target, true);
                made.Add(target);
            }
            return made;
        }

        public static string AttachSigned(string folder, string kind, string numberText, string source)
        {
            Directory.CreateDirectory(folder);
            if (!string.Equals(Path.GetExtension(source), ".pdf", StringComparison.OrdinalIgnoreCase))
            {
                // another type of file: kept as it is, a scan before it is replaced
                string old;
                while ((old = SignedOtherFile(folder, kind, numberText)) != null)
                {
                    File.SetAttributes(old, FileAttributes.Normal);
                    File.Delete(old);
                }
                string other = Path.Combine(folder, kind + " " + numberText + " (signed)" + Path.GetExtension(source));
                File.Copy(source, other, true);
                return other;
            }
            string target = SignedPdfPath(folder, kind, numberText);
            if (File.Exists(target))
            {
                File.SetAttributes(target, FileAttributes.Normal);
            }
            if (!string.Equals(Path.GetFullPath(source), Path.GetFullPath(target), StringComparison.OrdinalIgnoreCase))
            {
                File.Copy(source, target, true);
            }
            File.SetAttributes(target, FileAttributes.ReadOnly);
            return target;
        }

        // Every file that was uploaded for the dispatch: the signed invoice, DC and packing list (all their files), the e-way slip and the LR.
        public static List<string> DispatchFiles(string folder, string invoiceNoText, string dcNoText)
        {
            var list = new List<string>();
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return list;
            var kinds = new[] { Tuple.Create(SignedInvoice, invoiceNoText), Tuple.Create(SignedDc, dcNoText), Tuple.Create(SignedPacking, invoiceNoText) };
            foreach (var k in kinds)
            {
                string plain = SignedPdfPath(folder, k.Item1, k.Item2);
                if (File.Exists(plain) && (File.GetAttributes(plain) & FileAttributes.ReadOnly) != 0) list.Add(plain);
                list.AddRange(SignedNumberedPdfs(folder, k.Item1, k.Item2).OrderBy(x => x, StringComparer.OrdinalIgnoreCase));
                list.AddRange(Directory.GetFiles(folder, k.Item1 + " " + k.Item2 + " (signed)*.*").OrderBy(x => x, StringComparer.OrdinalIgnoreCase));
            }
            foreach (var name in new[] { EwayName, LrName })
            {
                list.AddRange(Directory.GetFiles(folder, name + "*")
                    .Where(x => !Path.GetFileName(x).StartsWith("~$") && !string.Equals(Path.GetExtension(x), ".tmp", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(x => x, StringComparer.OrdinalIgnoreCase));
            }
            return list.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }

        // "Dispatch Documents_007.zip" in the invoice folder, with the uploaded files. Returns null when nothing was uploaded.
        public static string ZipDispatch(string folder, string invoiceNoText, string dcNoText, out int count)
        {
            var files = DispatchFiles(folder, invoiceNoText, dcNoText);
            count = files.Count;
            if (files.Count == 0) return null;
            string zipPath = Path.Combine(folder, "Dispatch Documents_" + invoiceNoText + ".zip");
            if (File.Exists(zipPath)) { File.SetAttributes(zipPath, FileAttributes.Normal); File.Delete(zipPath); }
            using (var fs = new FileStream(zipPath, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                foreach (var file in files)
                {
                    var entry = zip.CreateEntry(Path.GetFileName(file), CompressionLevel.Optimal);
                    using (var input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (var output = entry.Open())
                    {
                        input.CopyTo(output);
                    }
                }
            }
            return zipPath;
        }

        public static string InvoiceFile(string folder, Invoice inv) { return Path.Combine(folder, "Invoice " + inv.InvoiceNoText + ".xlsx"); }
        public static string DcFile(string folder, Invoice inv) { return Path.Combine(folder, "DC " + inv.DcNoText + ".xlsx"); }
        public static string PackingFile(string folder, Invoice inv) { return Path.Combine(folder, "Packing List " + inv.InvoiceNoText + ".docx"); }

        // The names of the three templates that are missing (empty when all are there).
        public static List<string> MissingTemplates()
        {
            var missing = new List<string>();
            if (!File.Exists(InvoiceTemplate)) missing.Add(InvoiceTemplate);
            if (!File.Exists(DcTemplate)) missing.Add(DcTemplate);
            if (!File.Exists(PackingTemplate)) missing.Add(PackingTemplate);
            return missing;
        }

        // ---- Text of the client --------------------------------------------------

        // The client is addressed as M/s, and the country (India) is left out:
        //   M/s Client Name,
        //   Address line 1,
        //   Address line 2,
        //   District,
        //   State - Pincode
        public static string OfficeAddress(Party p, string separator)
        {
            if (p == null) return "";
            return Join(separator, MessrsName(p), p.AddressLine1, p.AddressLine2, p.District,
                        Join(" - ", p.State, p.Pincode));
        }

        // The mill address is where the goods go; without one the office address is used.
        public static string MillAddress(Party p, string separator)
        {
            if (p == null) return "";
            if (!p.HasMillAddress) return OfficeAddress(p, separator);
            return Join(separator, MessrsName(p), p.MillAddressLine1, p.MillAddressLine2, p.MillDistrict,
                        Join(" - ", p.MillState, p.MillPincode));
        }

        private static string MessrsName(Party p)
        {
            string name = (p.Name ?? "").Trim();
            if (name.StartsWith("M/s", StringComparison.OrdinalIgnoreCase) || name.StartsWith("M/s.", StringComparison.OrdinalIgnoreCase))
            {
                return name;
            }
            return "M/s " + name;
        }

        private static string Join(string separator, params string[] parts)
        {
            return string.Join(separator, parts.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()));
        }

        private static Dictionary<string, string> Tokens(Invoice inv, Party client, string separator)
        {
            // longer names first, so that "#INV" never eats a part of another placeholder
            var t = new Dictionary<string, string>();
            t["#ClientOfficeAddress"] = OfficeAddress(client, separator);
            t["#ClientMillAddress"] = MillAddress(client, separator);
            t["#ClientGST"] = client == null ? "" : (client.GstNo ?? "");
            t["#TransporterName"] = inv.TransporterName ?? "";
            t["#AMOUNTWORDS"] = NumberWords.Rupees(inv.Total);
            t["#VEHICLENO"] = inv.VehicleNo ?? "";
            t["#PERMITNO"] = inv.PermitNo ?? "";
            t["#ORDERNOS"] = inv.OrderNos ?? "";
            t["#PACKING"] = inv.PackingDetails ?? "";
            t["#LRNO"] = inv.LrNo ?? "";
            t["#DATE"] = inv.InvoiceDate.ToString("dd-MM-yyyy", CultureInfo.InvariantCulture);
            t["#INV"] = inv.InvoiceNoText;
            t["#DC"] = inv.DcNoText;
            // the financial year of the invoice date: 26 and 27 for 2026-27 (the templates write it as yy1-yy2)
            t["#yy1"] = FinancialYear.Yy1(inv.FinYear);
            t["#yy2"] = FinancialYear.Yy2(inv.FinYear);
            t["yy1"] = FinancialYear.Yy1(inv.FinYear);
            t["yy2"] = FinancialYear.Yy2(inv.FinYear);
            return t;
        }

        // ---- Generate ----------------------------------------------------------------

        // Makes the three files in the folder of the invoice. Returns the folder.
        // One Excel is started for both Excel files (starting it is the slow part), with the screen and events off.
        // The packing list is made without Word.
        public static string Generate(Invoice inv, Party client)
        {
            var missing = MissingTemplates();
            if (missing.Count > 0)
            {
                throw new FileNotFoundException("These templates are missing:\n" + string.Join("\n", missing));
            }
            // an invoice that is changed keeps its folder (it can have been moved)
            string folder = string.IsNullOrEmpty(inv.Folder) ? FolderFor(inv) : inv.Folder;
            Directory.CreateDirectory(folder);
            inv.Folder = folder;

            RunExcel(inv, client, folder);
            FillPacking(PackingTemplate, PackingFile(folder, inv), inv, client);
            return folder;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void RunExcel(Invoice inv, Party client, string folder)
        {
            Excel.Application app = null;
            try
            {
                app = new Excel.Application { Visible = false, DisplayAlerts = false, ScreenUpdating = false, EnableEvents = false };
                FillExcel(app, InvoiceTemplate, InvoiceFile(folder, inv), inv, client, true);
                FillExcel(app, DcTemplate, DcFile(folder, inv), inv, client, false);
            }
            finally
            {
                if (app != null)
                {
                    try { app.Quit(); } catch { }
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void FillExcel(Excel.Application app, string template, string target, Invoice inv, Party client, bool isInvoice)
        {
            File.Copy(template, target, true);
            Excel.Workbook wb = null;
            try
            {
                wb = app.Workbooks.Open(target, UpdateLinks: 0, AddToMru: false);
                var ws = (Excel.Worksheet)wb.Worksheets[1];

                // 1. the table of items
                FillTable(ws, inv, isInvoice);

                // 2. totals (invoice only), by their labels, so that the template can be rearranged
                if (isInvoice)
                {
                    SetBesideLabel(ws, "Subtotal", inv.Subtotal);
                    var igstLabel = Find(ws, "IGST @");
                    if (igstLabel != null)
                    {
                        igstLabel.Value2 = "IGST @" + inv.IgstPercent.ToString("0.##", CultureInfo.InvariantCulture) + "%";
                        SetNumber(igstLabel.get_Offset(0, 1), inv.Tax);
                    }
                    // rows for these are added to the template by the user (a label with the amount in the cell beside it)
                    SetBesideLabel(ws, "Courier", inv.CourierCharges);
                    SetBesideLabel(ws, "Round Off", inv.RoundOff);
                    SetBesideLabel(ws, "Grand Total", inv.Total);
                }

                // 3. placeholders in cells and in text boxes (Excel puts the lines of an address in a cell after a comma and a line break)
                var tokens = Tokens(inv, client, ",\n");
                ReplaceTokensInCells(ws, tokens);
                ReplaceInShapes(ws, tokens);

                if (isInvoice)
                {
                    FitAmountWords(ws);
                }

                wb.Save();
            }
            finally
            {
                if (wb != null)
                {
                    wb.Close(false);
                }
            }
        }

        // A long amount in words must not be cut off: smaller letters, wrapped, with a taller row.
        private static void FitAmountWords(Excel.Worksheet ws)
        {
            var label = Find(ws, "Rupees in words");
            if (label == null)
            {
                return;
            }
            label.WrapText = true;
            label.Font.Size = 11;
            label.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            label.EntireRow.RowHeight = 36;
        }

        private static Excel.Range Find(Excel.Worksheet ws, string text)
        {
            return ws.Cells.Find(text, Type.Missing, Excel.XlFindLookIn.xlValues, Excel.XlLookAt.xlPart,
                                 Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext, false, Type.Missing, Type.Missing);
        }

        private static void SetNumber(Excel.Range cell, double value)
        {
            cell.NumberFormat = "#,##0.00";
            cell.Value2 = value;
        }

        private static void SetBesideLabel(Excel.Worksheet ws, string label, double value)
        {
            var found = Find(ws, label);
            if (found != null)
            {
                SetNumber(found.get_Offset(0, 1), value);
            }
        }

        private static void FillTable(Excel.Worksheet ws, Invoice inv, bool isInvoice)
        {
            Excel.ListObject lo = null;
            try
            {
                lo = ws.ListObjects["InvoiceDetails"];
            }
            catch
            {
                if (ws.ListObjects.Count > 0)
                {
                    lo = ws.ListObjects[1];
                }
            }
            if (lo == null)
            {
                throw new InvalidOperationException("The template has no table named InvoiceDetails.");
            }

            int count = inv.Lines.Count;
            if (count == 0)
            {
                return;
            }
            Excel.Range body = lo.DataBodyRange;
            int capacity = body.Rows.Count;
            if (count > capacity)
            {
                // add all the rows at once, inside the table, above its last row (the row below the table must not move into it)
                int insertAt = body.Row + capacity - 1;
                int extra = count - capacity;
                ((Excel.Range)ws.Range[insertAt + ":" + (insertAt + extra - 1), Type.Missing]).Insert(
                    Excel.XlInsertShiftDirection.xlShiftDown, Excel.XlInsertFormatOrigin.xlFormatFromLeftOrAbove);
                body = lo.DataBodyRange;
            }

            int firstRow = body.Row;
            int firstCol = body.Column;
            int lastRow = firstRow + count - 1;
            int cols = isInvoice ? 7 : 4;

            // all the values go into the sheet with ONE call (a call for every cell is slow)
            var data = new object[count, cols];
            for (int i = 0; i < count; i++)
            {
                var line = inv.Lines[i];
                data[i, 0] = (i + 1).ToString(CultureInfo.InvariantCulture);
                data[i, 1] = line.Description ?? "";
                data[i, 2] = line.ItemCode ?? "";
                if (isInvoice)
                {
                    // S.No., Description, Item Code, HSN Code, Quantity, Unit price, Amount
                    data[i, 3] = line.Hsn ?? "";
                    data[i, 4] = line.Qty;
                    data[i, 5] = line.NetPrice;      // the rate after the discount
                    data[i, 6] = line.Amount;
                }
                else
                {
                    // S.No., Description, Item Code, Quantity
                    data[i, 3] = line.Qty;
                }
            }

            // the number formats of the columns (text columns as text, so that codes keep their zeros)
            SetFormat(ws, firstRow, lastRow, firstCol + 0, "@");
            SetFormat(ws, firstRow, lastRow, firstCol + 1, "@");
            SetFormat(ws, firstRow, lastRow, firstCol + 2, "@");
            if (isInvoice)
            {
                SetFormat(ws, firstRow, lastRow, firstCol + 3, "@");
                SetFormat(ws, firstRow, lastRow, firstCol + 4, "0.####");
                SetFormat(ws, firstRow, lastRow, firstCol + 5, "#,##0.00");
                SetFormat(ws, firstRow, lastRow, firstCol + 6, "#,##0.00");
            }
            else
            {
                SetFormat(ws, firstRow, lastRow, firstCol + 3, "0.####");
            }

            Excel.Range all = ws.Range[ws.Cells[firstRow, firstCol], ws.Cells[lastRow, firstCol + cols - 1]];
            all.Value2 = data;
            ws.Range[ws.Cells[firstRow, firstCol + 1], ws.Cells[lastRow, firstCol + 1]].WrapText = true;
            all.EntireRow.AutoFit();
        }

        private static void SetFormat(Excel.Worksheet ws, int firstRow, int lastRow, int col, string format)
        {
            ws.Range[ws.Cells[firstRow, col], ws.Cells[lastRow, col]].NumberFormat = format;
        }

        // Replaces the placeholders in the cells. The cells are read in one go, and only the cells that have a "#" are touched
        // (a search of the whole sheet for every placeholder is slow). The rest of the formatting of a cell stays.
        private static void ReplaceTokensInCells(Excel.Worksheet ws, Dictionary<string, string> tokens)
        {
            Excel.Range used = ws.UsedRange;
            int top = used.Row;
            int left = used.Column;
            object raw = used.Value2;
            var hits = new List<int[]>();
            var array = raw as object[,];
            if (array != null)
            {
                int rowBase = array.GetLowerBound(0);
                int colBase = array.GetLowerBound(1);
                for (int r = array.GetLowerBound(0); r <= array.GetUpperBound(0); r++)
                {
                    for (int c = array.GetLowerBound(1); c <= array.GetUpperBound(1); c++)
                    {
                        var text = array[r, c] as string;
                        if (text != null && HasToken(text))
                        {
                            hits.Add(new[] { top + r - rowBase, left + c - colBase });
                        }
                    }
                }
            }
            else if (raw is string && HasToken((string)raw))
            {
                hits.Add(new[] { top, left });
            }

            foreach (var hit in hits)
            {
                var cell = (Excel.Range)ws.Cells[hit[0], hit[1]];
                foreach (var pair in tokens)
                {
                    ReplaceInCell(cell, pair.Key, pair.Value);
                }
            }
        }

        private static void ReplaceInCell(Excel.Range cell, string token, string value)
        {
            int guard = 0;
            while (guard++ < 20)
            {
                string text = Convert.ToString(cell.Value2) ?? "";
                int index = text.IndexOf(token, StringComparison.Ordinal);
                if (index < 0)
                {
                    return;
                }
                try
                {
                    cell.get_Characters(index + 1, token.Length).Text = value;
                }
                catch
                {
                    cell.Value2 = text.Replace(token, value);
                }
            }
        }

        // Text boxes (such as Bill To and Ship To) are not cells, so they are looked at one by one.
        private static void ReplaceInShapes(Excel.Worksheet ws, Dictionary<string, string> tokens)
        {
            foreach (Excel.Shape shape in ws.Shapes)
            {
                try
                {
                    dynamic frame = shape.TextFrame;
                    dynamic chars = frame.Characters(Type.Missing, Type.Missing);
                    string text = chars.Text;
                    if (string.IsNullOrEmpty(text) || !HasToken(text))
                    {
                        continue;
                    }
                    foreach (var pair in tokens)
                    {
                        int index = text.IndexOf(pair.Key, StringComparison.Ordinal);
                        if (index >= 0)
                        {
                            dynamic part = frame.Characters(index + 1, pair.Key.Length);
                            part.Text = pair.Value;
                            chars = frame.Characters(Type.Missing, Type.Missing);
                            text = chars.Text;
                        }
                    }
                }
                catch
                {
                    // a picture, line or group has no text: nothing to replace
                }
            }
        }

        // ---- Packing list (Word) ----------------------------------------------------------

        private static void FillPacking(string template, string target, Invoice inv, Party client)
        {
            File.Copy(template, target, true);
            XWN.DocX doc = null;
            try
            {
                doc = XWN.DocX.Load(target);
                var tokens = Tokens(inv, client, ", ");
                foreach (var paragraph in doc.Paragraphs)
                {
                    foreach (var pair in tokens)
                    {
                        if (paragraph.Text.Contains(pair.Key))
                        {
                            paragraph.ReplaceText(pair.Key, pair.Value);
                        }
                    }
                }

                var table = doc.Tables[0];
                // The items are listed case by case: a "Case 1" heading, then its items with their invoice serial numbers
                // (case 1: 1, 2, 3; case 2: 4, 6; case 3: 5). Items without a case number come last, without a heading.
                var numbered = inv.Lines.Select((l, i) => new { Line = l, Serial = i + 1 }).ToList();
                bool anyCase = numbered.Any(n => !string.IsNullOrWhiteSpace(n.Line.CaseNo));
                var ordered = anyCase
                    ? numbered.OrderBy(n => string.IsNullOrWhiteSpace(n.Line.CaseNo) ? 1 : 0)
                              .ThenBy(n => CaseSortKey(n.Line.CaseNo))
                              .ThenBy(n => (n.Line.CaseNo ?? "").Trim(), StringComparer.OrdinalIgnoreCase)
                              .ThenBy(n => n.Serial).ToList()
                    : numbered;
                int rowNumber = 1;
                string lastCase = null;
                foreach (var entry in ordered)
                {
                    var line = entry.Line;
                    string caseNo = (line.CaseNo ?? "").Trim();
                    if (anyCase && caseNo.Length > 0 && !string.Equals(caseNo, lastCase, StringComparison.OrdinalIgnoreCase))
                    {
                        table.InsertRow(rowNumber);
                        table.Rows[rowNumber].Cells[2].Paragraphs[0].Append("Case " + caseNo).Bold();
                        rowNumber++;
                    }
                    lastCase = caseNo;
                    table.InsertRow(rowNumber);
                    var cells = table.Rows[rowNumber].Cells;
                    cells[0].Paragraphs[0].Append(entry.Serial.ToString(CultureInfo.InvariantCulture));
                    cells[1].Paragraphs[0].Append(PoNumberText.CombineText(line.OrderNos));
                    cells[2].Paragraphs[0].Append((line.Description ?? "").Replace("\n", " "));
                    cells[3].Paragraphs[0].Append(PoFields.FormatQty(line.Qty));
                    rowNumber++;
                }
                if (inv.Lines.Count > 0)
                {
                    table.RemoveRow(rowNumber);     // the empty row of the template
                }
                doc.Save();
            }
            finally
            {
                if (doc != null)
                {
                    doc.Dispose();
                }
            }
        }

        // Case numbers sort as numbers when they are numbers (2 before 10), otherwise after them as text.
        private static double CaseSortKey(string caseNo)
        {
            double n;
            return double.TryParse((caseNo ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out n) ? n : double.MaxValue;
        }

        // ---- PDF (on request) --------------------------------------------------------------

        // Makes a PDF of every file of the invoice folder (also after the files were edited by hand).
        // Returns the PDF files made.
        public static List<string> ConvertToPdf(string folder)
        {
            var made = new List<string>();
            var excelFiles = Directory.GetFiles(folder, "*.xlsx").Where(f => !Path.GetFileName(f).StartsWith("~$")).ToList();
            var wordFiles = Directory.GetFiles(folder, "*.docx").Where(f => !Path.GetFileName(f).StartsWith("~$")).ToList();

            try
            {
                if (excelFiles.Count > 0)
                {
                    ExcelToPdf(excelFiles, made);
                }
                if (wordFiles.Count > 0)
                {
                    WordToPdf(wordFiles, made);
                }
            }
            finally
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            return made;
        }

        private static bool IsProtected(string pdf)
        {
            return File.Exists(pdf) && (File.GetAttributes(pdf) & FileAttributes.ReadOnly) != 0;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void ExcelToPdf(List<string> files, List<string> made)
        {
            Excel.Application app = null;
            try
            {
                app = new Excel.Application { Visible = false, DisplayAlerts = false };
                foreach (var file in files)
                {
                    Excel.Workbook wb = null;
                    try
                    {
                        string pdf = Path.ChangeExtension(file, ".pdf");
                        if (IsProtected(pdf))
                        {
                            continue;       // the signed scan is the final document
                        }
                        wb = app.Workbooks.Open(file, ReadOnly: true);
                        wb.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, pdf);
                        made.Add(pdf);
                    }
                    finally
                    {
                        if (wb != null)
                        {
                            wb.Close(false);
                        }
                    }
                }
            }
            finally
            {
                if (app != null)
                {
                    app.Quit();
                }
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void WordToPdf(List<string> files, List<string> made)
        {
            MOIW.Application app = null;
            try
            {
                app = new MOIW.Application { Visible = false };
                foreach (var file in files)
                {
                    MOIW.Document doc = null;
                    try
                    {
                        string pdf = Path.ChangeExtension(file, ".pdf");
                        if (IsProtected(pdf))
                        {
                            continue;
                        }
                        doc = app.Documents.Open(file, ReadOnly: true);
                        doc.ExportAsFixedFormat(pdf, MOIW.WdExportFormat.wdExportFormatPDF);
                        made.Add(pdf);
                    }
                    finally
                    {
                        if (doc != null)
                        {
                            doc.Close(false);
                        }
                    }
                }
            }
            finally
            {
                if (app != null)
                {
                    app.Quit();
                }
            }
        }
    }
}