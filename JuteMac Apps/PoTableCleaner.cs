using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace JuteMac_Apps
{
    // Tidies the table that was read from a purchase order PDF (the PDF is often made from an Excel sheet):
    //  - the many spaces and line breaks inside a cell are made single spaces,
    //  - when the PDF has no Item Code column, the code at the start of the description becomes a column of its own,
    //  - indent numbers, tax (IGST 18%) and total value that sit inside the description are removed from it.
    public static class PoTableCleaner
    {
        private static readonly Regex Spaces = new Regex(@"\s+", RegexOptions.Compiled);

        // "Indent No : M/GN/2526/01422 17/11/2025", "Indent & Date ..."
        private static readonly Regex Indent = new Regex(
            @"\bindent\s*(?:no\.?|number|#)?\s*(?:&|and)?\s*(?:date)?\s*[:\-]?\s*[A-Z0-9/\-.]*\d[A-Z0-9/\-.]*(?:\s+\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4})?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // "Indent Item No: 10", "Indent item no. 0010"
        private static readonly Regex IndentItem = new Regex(
            @"\bindent\s*item\s*(?:no\.?|number|#)?\s*[:\-]?\s*[A-Z0-9/\-.]*\d[A-Z0-9/\-.]*",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // "Indent Document Date: 17.11.2025", "Indent doc. date 17/11/2025"
        private static readonly Regex IndentDocDate = new Regex(
            @"\bindent\s*doc(?:ument|\.)?\s*date\s*[:\-]?\s*(?:\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4})?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // "IGST: 729.00", "IGST Value 729.00" (tax with an amount but no percent)
        private static readonly Regex TaxAmount = new Regex(
            @"\b[ICS]GST\s*(?:value|amount|amt)?\s*[:\-]?\s*(?:rs\.?|inr|₹)?\s*[\d,]+\.\d{2}",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // a real HSN / SAC code: 4 to 8 digits
        private static readonly Regex HsnCode = new Regex(@"\b\d{4,8}\b", RegexOptions.Compiled);

        // "1. IGST 18%", "CGST @ 9% 405.60", "GST 18 %"
        private static readonly Regex Tax = new Regex(
            @"(?:\b\d{1,2}\.\s*)?\b(?:[ICS]GST|GST|VAT|tax)\s*[:@\-]?\s*\d+(?:\.\d+)?\s*%(?:\s*[:\-]?\s*[\d,]+\.\d{2})?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // "Total Value : 4,056.00", "Basic Value 4056.00", "Total amount: Rs. 1200"
        private static readonly Regex TotalValue = new Regex(
            @"\b(?:total|basic)\s*(?:value|amount)\s*[:\-]?\s*(?:rs\.?|inr|₹)?\s*[\d,]+(?:\.\d+)?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // "Item Code : 23620048"
        private static readonly Regex LabelledCode = new Regex(
            @"\b(?:item\s*)?code\s*[:\-]\s*([A-Z0-9][A-Z0-9\-_/.]*)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // a first word that is a code: at least 4 characters and with a digit, such as 23620048 or MC-1205/A
        private static readonly Regex LeadingCode = new Regex(
            @"^([A-Z0-9][A-Z0-9\-_/.]{3,})\s+(?=\S)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string Tidy(string text)
        {
            return Spaces.Replace(text ?? "", " ").Trim();
        }

        public static PdfTable Clean(PdfTable table)
        {
            if (table == null || table.Rows == null || table.Columns == null || table.Columns.Length < 2)
            {
                return table;
            }

            // white space of every cell
            foreach (var row in table.Rows)
            {
                for (int i = 0; i < row.Length; i++)
                {
                    row[i] = Tidy(row[i]);
                }
            }

            int codeCol = FindColumn(table.Columns, @"^(?!.*hsn).*(part|code|item\s*no)", -1);
            int descCol = FindColumn(table.Columns, @"(description|particular|product|material|item)", codeCol);
            if (descCol < 0)
            {
                return table;
            }

            // part of the description sometimes lands in the HSN column: keep only the code there, the rest goes back
            int hsnCol = FindColumn(table.Columns, @"(hsn|sac)", descCol);
            if (hsnCol >= 0)
            {
                foreach (var row in table.Rows)
                {
                    if (hsnCol >= row.Length || descCol >= row.Length)
                    {
                        continue;
                    }
                    string hsn = row[hsnCol];
                    var m = HsnCode.Match(hsn);
                    if (m.Success)
                    {
                        string rest = Tidy(hsn.Remove(m.Index, m.Length));
                        if (rest.Length > 0)
                        {
                            // text before the code belongs before the description; text after it continues the description
                            string before = Tidy(hsn.Substring(0, m.Index));
                            string after = Tidy(hsn.Substring(m.Index + m.Length));
                            row[descCol] = Tidy(before + " " + row[descCol] + " " + after);
                        }
                        row[hsnCol] = m.Value;
                    }
                    else if (hsn.Length > 0)
                    {
                        // no code at all: it is all description
                        row[descCol] = Tidy(row[descCol] + " " + hsn);
                        row[hsnCol] = "";
                    }
                }
            }

            // indent, tax and total value out of the description
            foreach (var row in table.Rows)
            {
                if (descCol < row.Length)
                {
                    row[descCol] = Strip(row[descCol]);
                }
            }

            // a code inside the description, when the PDF has no code column
            if (codeCol < 0)
            {
                var codes = new List<string>();
                bool any = false;
                foreach (var row in table.Rows)
                {
                    string code = "";
                    if (descCol < row.Length)
                    {
                        string desc = row[descCol];
                        var labelled = LabelledCode.Match(desc);
                        if (labelled.Success && Regex.IsMatch(labelled.Groups[1].Value, @"\d"))
                        {
                            code = labelled.Groups[1].Value.Trim('.', '-', '/');
                            desc = Tidy(desc.Remove(labelled.Index, labelled.Length));
                        }
                        else
                        {
                            var lead = LeadingCode.Match(desc);
                            if (lead.Success && Regex.IsMatch(lead.Groups[1].Value, @"\d"))
                            {
                                code = lead.Groups[1].Value;
                                desc = Tidy(desc.Substring(lead.Length));
                            }
                        }
                        row[descCol] = desc.Trim(' ', ',', ';', '-', ':');
                    }
                    codes.Add(code);
                    any |= code.Length > 0;
                }

                if (any)
                {
                    // the new column goes in front of the description
                    var columns = table.Columns.ToList();
                    columns.Insert(descCol, "Item Code");
                    table.Columns = columns.ToArray();
                    for (int r = 0; r < table.Rows.Count; r++)
                    {
                        var old = table.Rows[r];
                        var row = new List<string>(old);
                        while (row.Count < columns.Count - 1)
                        {
                            row.Add("");
                        }
                        row.Insert(descCol, codes[r]);
                        table.Rows[r] = row.ToArray();
                    }
                }
            }
            return table;
        }

        private static string Strip(string description)
        {
            string text = description ?? "";
            text = IndentItem.Replace(text, " ");
            text = IndentDocDate.Replace(text, " ");
            text = Indent.Replace(text, " ");
            text = TaxAmount.Replace(text, " ");
            text = Tax.Replace(text, " ");
            text = TotalValue.Replace(text, " ");
            return Tidy(text).Trim(' ', ',', ';', '-', ':');
        }

        private static int FindColumn(string[] columns, string pattern, int exclude)
        {
            var rx = new Regex(pattern, RegexOptions.IgnoreCase);
            for (int i = 0; i < columns.Length; i++)
            {
                if (i != exclude && rx.IsMatch(columns[i] ?? ""))
                {
                    return i;
                }
            }
            return -1;
        }
    }
}
