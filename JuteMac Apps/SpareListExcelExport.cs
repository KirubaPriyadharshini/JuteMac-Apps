using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace JuteMac_Apps
{
    // Writes the spare list to an .xlsx file with Microsoft Excel (Microsoft.Office.Interop.Excel).
    // One worksheet is created for every assembly name; items without an assembly name go to "(No Assembly)".
    // Excel must be installed on the computer.
    public static class SpareListExcelExport
    {
        private const string NoAssemblyName = "(No Assembly)";
        private const int TitleRow = 1;
        private const int GroupRow = 2;
        private const int HeaderRow = 3;
        private const int FirstDataRow = 4;

        private static readonly Color Blue = ColorTranslator.FromHtml("#07689F");
        private static readonly Color Line = ColorTranslator.FromHtml("#B8C7D3");

        private class ColumnDef
        {
            public string Header;
            public string Group;          // null = the header spans both header rows
            public double Width;          // in Excel character units
            public bool Numeric;
            public string Format;
            public Func<SpareItem, int, object> Value;
        }

        // Returns the number of worksheets written.
        public static int Export(List<SpareItem> items, List<LookupItem> processTypes, string path, string categoryName)
        {
            try
            {
                return DoExport(items, processTypes, path, categoryName);
            }
            finally
            {
                // Lets go of any COM wrappers still waiting, so the Excel process really ends.
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static int DoExport(List<SpareItem> items, List<LookupItem> processTypes, string path, string categoryName)
        {
            var groups = items
                .GroupBy(i => (i.AssemblyName ?? "").Trim(), StringComparer.OrdinalIgnoreCase)
                .OrderBy(g => g.Key.Length == 0 ? 1 : 0)
                .ThenBy(g => g.Key, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
            var columns = BuildColumns(processTypes);

            Excel.Application app = null;
            Excel.Workbook workbook = null;
            Excel.Sheets sheets = null;
            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;

                workbook = app.Workbooks.Add();
                sheets = workbook.Worksheets;

                // A new workbook comes with a few empty sheets: keep one and reuse it.
                while (sheets.Count > 1)
                {
                    var extra = (Excel.Worksheet)sheets[sheets.Count];
                    extra.Delete();
                    Release(extra);
                }

                var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Excel.Worksheet previous = null;
                foreach (var group in groups)
                {
                    Excel.Worksheet sheet;
                    if (previous == null)
                    {
                        sheet = (Excel.Worksheet)sheets[1];
                    }
                    else
                    {
                        sheet = (Excel.Worksheet)sheets.Add(Type.Missing, previous, Type.Missing, Type.Missing);
                        Release(previous);
                    }
                    previous = sheet;

                    var assembly = group.Key;
                    sheet.Name = SheetName(assembly.Length == 0 ? NoAssemblyName : assembly, usedNames);
                    WriteSheet(app, sheet, categoryName ?? "", assembly, group.ToList(), columns);
                }
                Release(previous);

                // Open on the first sheet
                var first = (Excel.Worksheet)sheets[1];
                first.Activate();
                Release(first);

                workbook.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
                return groups.Count;
            }
            finally
            {
                if (workbook != null)
                {
                    try { workbook.Close(false); } catch (COMException) { }
                }
                if (app != null)
                {
                    try { app.Quit(); } catch (COMException) { }
                }
                Release(sheets);
                Release(workbook);
                Release(app);
            }
        }

        private static List<ColumnDef> BuildColumns(List<LookupItem> processTypes)
        {
            var list = new List<ColumnDef>
            {
                new ColumnDef { Header = "Sl. No.", Width = 6, Numeric = true, Value = (i, n) => n },
                new ColumnDef { Header = "Item Code", Width = 14, Value = (i, n) => i.ItemCode },
                new ColumnDef { Header = "Part No.", Width = 14, Value = (i, n) => i.PartNo },
                new ColumnDef { Header = "Item Name", Width = 26, Value = (i, n) => i.ItemName },
                new ColumnDef { Header = "Qty", Width = 6, Numeric = true, Value = (i, n) => i.Qty },
                new ColumnDef { Header = "Material", Width = 12, Value = (i, n) => i.Material },
                new ColumnDef { Header = "Specification", Group = "Raw Material", Width = 18, Value = (i, n) => i.Specification },
                new ColumnDef { Header = "Rate / kg", Group = "Raw Material", Width = 11, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.RatePerKg },
                new ColumnDef { Header = "Weight", Group = "Raw Material", Width = 10, Numeric = true, Format = "#,##0.000", Value = (i, n) => i.Weight },
                new ColumnDef { Header = "Rate", Group = "Raw Material", Width = 11, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.RawRate }
            };

            foreach (var type in processTypes)
            {
                var id = type.Id;
                list.Add(new ColumnDef
                {
                    Header = type.Name,
                    Group = "Process Cost",
                    Width = 11,
                    Numeric = true,
                    Format = "#,##0.00",
                    Value = (i, n) =>
                    {
                        var cost = i.GetProcessCost(id);
                        return cost == 0 ? null : (object)cost;
                    }
                });
            }

            list.Add(new ColumnDef { Header = "Total Process Cost", Width = 12, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.TotalProcess });
            list.Add(new ColumnDef { Header = "Actual Cost", Width = 12, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.ActualCost });
            list.Add(new ColumnDef { Header = "Profit %", Width = 9, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.ProfitPercent });
            list.Add(new ColumnDef { Header = "Selling Price", Width = 13, Numeric = true, Format = "#,##0.00", Value = (i, n) => i.SellingPrice });
            return list;
        }

        private static void WriteSheet(Excel.Application app, Excel.Worksheet sheet, string category, string assembly,
                                       List<SpareItem> items, List<ColumnDef> columns)
        {
            int colCount = columns.Count;
            int lastRow = FirstDataRow + items.Count - 1;

            // Title
            With(sheet, "A" + TitleRow, r =>
            {
                r.Value2 = Text("Spare List - " + (category.Length > 0 ? category + " - " : "") + (assembly.Length == 0 ? NoAssemblyName : assembly));
                r.Font.Bold = true;
                r.Font.Size = 13;
                r.Font.Color = ColorTranslator.ToOle(Blue);
            });

            // Header texts (two rows) written in one go
            var header = new object[2, colCount];
            for (int c = 0; c < colCount; c++)
            {
                var def = columns[c];
                bool firstOfGroup = def.Group != null && (c == 0 || columns[c - 1].Group != def.Group);
                header[0, c] = def.Group == null ? def.Header : (firstOfGroup ? def.Group : null);
                header[1, c] = def.Header;
            }
            With(sheet, Address(1, GroupRow) + ":" + Address(colCount, HeaderRow), r => r.Value2 = header);

            // Data rows written in one go
            var data = new object[items.Count, colCount];
            for (int row = 0; row < items.Count; row++)
            {
                for (int c = 0; c < colCount; c++)
                {
                    var value = columns[c].Value(items[row], row + 1);
                    var text = value as string;
                    data[row, c] = text != null ? Text(text) : value;
                }
            }
            With(sheet, Address(1, FirstDataRow) + ":" + Address(colCount, lastRow), r => r.Value2 = data);

            // Header formatting: merge each group over its columns and plain headers over both rows
            for (int c = 0; c < colCount; c++)
            {
                var group = columns[c].Group;
                int cc = c + 1;
                if (group == null)
                {
                    With(sheet, Address(cc, GroupRow) + ":" + Address(cc, HeaderRow), r => r.Merge());
                }
                else if (c == 0 || columns[c - 1].Group != group)
                {
                    int end = c;
                    while (end + 1 < colCount && columns[end + 1].Group == group)
                    {
                        end++;
                    }
                    With(sheet, Address(cc, GroupRow) + ":" + Address(end + 1, GroupRow), r => r.Merge());
                }
            }
            With(sheet, Address(1, GroupRow) + ":" + Address(colCount, HeaderRow), r =>
            {
                r.Interior.Color = ColorTranslator.ToOle(Blue);
                r.Font.Color = ColorTranslator.ToOle(Color.White);
                r.Font.Bold = true;
                r.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                r.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                r.WrapText = true;
                SetBorders(r);
            });

            // Data formatting: borders, wrapped text, number formats, light bands
            var dataAddress = Address(1, FirstDataRow) + ":" + Address(colCount, lastRow);
            With(sheet, dataAddress, r =>
            {
                r.WrapText = true;
                r.VerticalAlignment = Excel.XlVAlign.xlVAlignTop;
                SetBorders(r);
            });
            for (int c = 0; c < colCount; c++)
            {
                var def = columns[c];
                int cc = c + 1;
                var columnData = Address(cc, FirstDataRow) + ":" + Address(cc, lastRow);
                With(sheet, columnData, r =>
                {
                    if (def.Numeric)
                    {
                        r.HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;
                    }
                    if (def.Format != null)
                    {
                        r.NumberFormat = def.Format;
                    }
                });
                With(sheet, Address(cc, 1), r => r.EntireColumn.ColumnWidth = def.Width);
            }
            for (int row = FirstDataRow; row <= lastRow; row += 2)
            {
                With(sheet, Address(1, row) + ":" + Address(colCount, row), r => r.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(247, 250, 252)));
            }

            // Show the whole text of every cell: widths are fixed above, so the rows grow to fit the wrapped text
            With(sheet, dataAddress, r => r.EntireRow.AutoFit());
            With(sheet, "A" + GroupRow, r => r.EntireRow.RowHeight = 20);
            With(sheet, "A" + HeaderRow, r => r.EntireRow.RowHeight = 32);

            // Keep the headers in view and print on one page width. Both can fail on a PC without a window or printer, which is harmless.
            try
            {
                sheet.Activate();
                var window = app.ActiveWindow;
                window.FreezePanes = false;
                window.SplitColumn = 0;
                window.SplitRow = HeaderRow;
                window.FreezePanes = true;
                Release(window);
            }
            catch (COMException) { }
            try
            {
                var setup = sheet.PageSetup;
                setup.Orientation = Excel.XlPageOrientation.xlLandscape;
                setup.Zoom = false;
                setup.FitToPagesWide = 1;
                setup.FitToPagesTall = false;
                setup.PrintTitleRows = "$" + GroupRow + ":$" + HeaderRow;
                Release(setup);
            }
            catch (COMException) { }
        }

        private static void SetBorders(Excel.Range range)
        {
            var borders = range.Borders;
            borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            borders.Color = ColorTranslator.ToOle(Line);
            Release(borders);
        }

        // Runs the action on the range and then releases it.
        private static void With(Excel.Worksheet sheet, string address, Action<Excel.Range> action)
        {
            var range = sheet.Range[address];
            try
            {
                action(range);
            }
            finally
            {
                Release(range);
            }
        }

        // Excel treats text that starts with = + - @ as a formula. A leading apostrophe keeps it as plain text.
        private static string Text(string value)
        {
            if (value.Length > 0 && "=+-@".IndexOf(value[0]) >= 0)
            {
                return "'" + value;
            }
            return value;
        }

        // Column number (1 based) and row to an A1 address.
        private static string Address(int column, int row)
        {
            var letters = "";
            int n = column;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                letters = (char)('A' + rem) + letters;
                n = (n - 1) / 26;
            }
            return letters + row.ToString(CultureInfo.InvariantCulture);
        }

        // A valid, unique worksheet name: at most 31 characters, none of  \ / ? * [ ] :
        private static string SheetName(string wanted, HashSet<string> used)
        {
            var chars = wanted.Select(ch => "\\/?*[]:".IndexOf(ch) >= 0 ? '-' : ch).ToArray();
            var name = new string(chars).Trim().Trim('\'');
            if (name.Length == 0)
            {
                name = "Sheet";
            }
            if (name.Length > 31)
            {
                name = name.Substring(0, 31).TrimEnd();
            }

            var candidate = name;
            int counter = 2;
            while (!used.Add(candidate))
            {
                var suffix = " (" + counter.ToString(CultureInfo.InvariantCulture) + ")";
                candidate = (name.Length + suffix.Length > 31 ? name.Substring(0, 31 - suffix.Length) : name) + suffix;
                counter++;
            }
            return candidate;
        }

        private static void Release(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
    }
}