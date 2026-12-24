using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.parser;

namespace JuteMac_Apps
{
    // The table found in a PDF.
    public class PdfTable
    {
        public string[] Columns { get; set; }
        public List<string[]> Rows { get; set; }
    }

    // Reads the table of a purchase order PDF with iTextSharp.
    //
    // iTextSharp gives the text of a page together with the position of every character, but it has no idea of
    // tables. So the table is rebuilt from the positions:
    //   1. characters on the same height form a line; characters that are close together form a cell
    //   2. the first line that looks like column headings (several cells, words such as Qty / Description / Rate)
    //      defines the columns; a heading that goes on in the lines below it (Sl. / No., Discount / Charges / Tax Info)
    //      is joined into one heading
    //   3. every cell of the lines below is put in the column whose heading it lies under; a cell that reaches under
    //      two headings ("1 M/GN/") is split between them
    //   4. when the first column is a serial number, a line starts a new row where it has a number in that column,
    //      and every other line (a wrapped description, a date under a delivery column ...) belongs to the row above
    //      it; without a serial number column, a line with a single cell under a row is added to that row
    //   5. a heading printed again on the next page is skipped; a "Total" line, or a block such as "Terms",
    //      "Remarks" or "Payment", ends the table
    // This works for PDFs that contain real text (made by Word, Excel, Tally, SAP, "Print to PDF" ...). A scanned PDF
    // (a picture) has no text to read.
    public static class PdfTableReader
    {
        private const double LineTolerance = 2.5;      // characters this close in height are on the same line (points)

        private static readonly Regex HeadingWords = new Regex(
            @"(qty|quantity|description|particular|item|rate|price|amount|unit|uom|hsn|part|code|sl\.?\s*no|s\.?\s*no|sr\.?\s*no|material|product)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SerialHeading = new Regex(@"^(sl|s\.?\s*no|sr|serial|no)\b\.?", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DescriptionHeading = new Regex(@"(description|particular|product|material|item)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex CodeHeading = new Regex(@"(code|part|no\b)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // ends the table when the table has no serial number column
        private static readonly Regex EndOfTable = new Regex(
            @"^(grand\s*total|total|terms|notes?\b|amount in words|authori[sz]ed|signature|e\.?\s*&\s*o\.?e|payment|remarks|bank|additional|instructions)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // ends the table on this page when it has one (only where it stands at the left edge of the page, not in the
        // description): totals, terms, signatures, "Continued on next page", "Page 1 of 2"
        private static readonly Regex EndOfTableAtLeft = new Regex(
            @"^(terms|notes?\b|amount in words|authori[sz]ed|signature|e\.?\s*&\s*o\.?e|payment|remarks|bank|additional|instructions|declaration|contin|contd|carried|brought|page\s*\d|c/f|b/f)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TotalWord = new Regex(@"^(grand\s*)?total\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SubTotal = new Regex(@"^sub\s*total", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SerialNumber = new Regex(@"^\d+\.?$", RegexOptions.Compiled);

        private class Glyph
        {
            public string Text;
            public double X0, X1, Y;
        }

        private class Word
        {
            public string Text;
            public double X0, X1;
        }

        private class Cell
        {
            public string Text;
            public double X0, X1;
            public List<Word> Words = new List<Word>();
        }

        private class Column
        {
            public string Text;
            public double X0, X1;
        }

        private class TextLine
        {
            public int Page;
            public double Y;
            public List<Glyph> Glyphs = new List<Glyph>();
            public List<Cell> Cells = new List<Cell>();
            public string[] Row;                 // the cells put in the columns of the table
            public List<int> Filled;             // numbers of the columns that have text
            public int RowIndex = -1;            // index in the result when this line started a row (no serial number column)
        }

        // Collects every character of a page with its position.
        private class GlyphCollector : IRenderListener
        {
            public readonly List<Glyph> Glyphs = new List<Glyph>();

            public void BeginTextBlock() { }
            public void EndTextBlock() { }
            public void RenderImage(ImageRenderInfo renderInfo) { }

            public void RenderText(TextRenderInfo renderInfo)
            {
                foreach (TextRenderInfo character in renderInfo.GetCharacterRenderInfos())
                {
                    var text = FixText(character.GetText());
                    if (string.IsNullOrWhiteSpace(text))
                    {
                        continue;
                    }
                    var baseline = character.GetBaseline();
                    var start = baseline.GetStartPoint();
                    var end = baseline.GetEndPoint();
                    Glyphs.Add(new Glyph { Text = text, X0 = start[0], X1 = end[0], Y = start[1] });
                }
            }
        }

        // Some PDF printers ("Microsoft Print to PDF" ...) store the letters as private-use characters
        // U+F020..U+F0FF, which are the ordinary characters 0x20..0xFF plus 0xF000. They are turned back here.
        private static string FixText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }
            var chars = text.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                if (chars[i] >= '\uF020' && chars[i] <= '\uF0FF')
                {
                    chars[i] = (char)(chars[i] - 0xF000);
                }
            }
            return new string(chars);
        }

        // ==================================================================
        // Public
        // ==================================================================

        // Returns the table of the PDF, or null when no table could be recognised.
        public static PdfTable ReadTable(string path)
        {
            return BuildTable(ReadLines(path));
        }

        // Fallback for a PDF without a recognisable table: every line of text becomes one row of a single column.
        public static PdfTable ReadTextLines(string path)
        {
            var rows = new List<string[]>();
            foreach (var line in ReadLines(path))
            {
                var text = string.Join(" ", line.Cells.Select(c => c.Text));
                if (text.Trim().Length > 0)
                {
                    rows.Add(new[] { text.Trim() });
                }
            }
            return rows.Count == 0 ? null : new PdfTable { Columns = new[] { "Text" }, Rows = rows };
        }

        // The lines of text of every page (index 0 = page 1).
        public static List<List<string>> ReadPageTexts(string path)
        {
            int pages;
            var reader = new PdfReader(path);
            try { pages = reader.NumberOfPages; }
            finally { reader.Close(); }
            var result = new List<List<string>>();
            for (int i = 0; i < pages; i++) result.Add(new List<string>());
            foreach (var line in ReadLines(path))
            {
                var text = string.Join(" ", line.Cells.Select(c => c.Text)).Trim();
                if (text.Length > 0 && line.Page >= 1 && line.Page <= pages)
                {
                    result[line.Page - 1].Add(text);
                }
            }
            return result;
        }

        // Every line of text of the PDF (cells of a line joined by a space).
        public static List<string> ReadAllText(string path)
        {
            var result = new List<string>();
            foreach (var line in ReadLines(path))
            {
                var text = string.Join(" ", line.Cells.Select(c => c.Text)).Trim();
                if (text.Length > 0)
                {
                    result.Add(text);
                }
            }
            return result;
        }

        // ==================================================================
        // Step 1 and 2: glyphs -> lines -> cells
        // ==================================================================

        private static List<TextLine> ReadLines(string path)
        {
            var lines = new List<TextLine>();
            var reader = new PdfReader(path);
            try
            {
                var parser = new PdfReaderContentParser(reader);
                for (int page = 1; page <= reader.NumberOfPages; page++)
                {
                    var collector = parser.ProcessContent(page, new GlyphCollector());
                    lines.AddRange(MakeLines(collector.Glyphs, page));
                }
            }
            finally
            {
                reader.Close();
            }
            return lines;
        }

        private static List<TextLine> MakeLines(List<Glyph> glyphs, int page)
        {
            var lines = new List<TextLine>();
            TextLine current = null;
            foreach (var glyph in glyphs.OrderByDescending(g => g.Y))      // top of the page first
            {
                if (current == null || Math.Abs(glyph.Y - current.Y) > LineTolerance)
                {
                    current = new TextLine { Page = page, Y = glyph.Y };
                    lines.Add(current);
                }
                current.Glyphs.Add(glyph);
            }

            foreach (var line in lines)
            {
                var ordered = line.Glyphs.OrderBy(g => g.X0).ToList();
                double typicalWidth = Median(ordered.Select(g => g.X1 - g.X0).ToList());
                double cellGap = Math.Max(2.5, 1.2 * typicalWidth);         // wider than this = a new cell
                double wordGap = 0.25 * typicalWidth;                       // wider than this = a space inside a cell

                Cell cell = null;
                Word word = null;
                var text = new StringBuilder();
                Glyph previous = null;
                foreach (var glyph in ordered)
                {
                    if (previous != null && cell != null && glyph.X0 - previous.X1 <= cellGap)
                    {
                        if (glyph.X0 - previous.X1 > wordGap)
                        {
                            text.Append(' ');
                            word = new Word { Text = glyph.Text, X0 = glyph.X0, X1 = glyph.X1 };
                            cell.Words.Add(word);
                        }
                        else
                        {
                            word.Text += glyph.Text;
                            word.X1 = glyph.X1;
                        }
                        text.Append(glyph.Text);
                        cell.X1 = glyph.X1;
                    }
                    else
                    {
                        if (cell != null)
                        {
                            cell.Text = text.ToString();
                        }
                        cell = new Cell { X0 = glyph.X0, X1 = glyph.X1 };
                        word = new Word { Text = glyph.Text, X0 = glyph.X0, X1 = glyph.X1 };
                        cell.Words.Add(word);
                        text = new StringBuilder(glyph.Text);
                        line.Cells.Add(cell);
                    }
                    previous = glyph;
                }
                if (cell != null)
                {
                    cell.Text = text.ToString();
                }
            }
            return lines;
        }

        private static double Median(List<double> values)
        {
            if (values.Count == 0)
            {
                return 0;
            }
            values.Sort();
            int middle = values.Count / 2;
            return values.Count % 2 == 1 ? values[middle] : (values[middle - 1] + values[middle]) / 2.0;
        }

        // ==================================================================
        // Step 3 to 5: lines -> table
        // ==================================================================

        private static double Overlap(double a0, double a1, double b0, double b1)
        {
            return Math.Min(a1, b1) - Math.Max(a0, b0);
        }

        // A heading printed with a space between the letters ("D E S C R I P T I O N") is joined up.
        private static string Heading(string text)
        {
            var clean = Clean(text);
            var tokens = clean.Split(' ');
            return tokens.Length >= 4 && tokens.All(t => t.Length == 1) ? string.Join("", tokens) : clean;
        }

        // A line below the heading that goes on with the heading: words without numbers, each under a heading.
        private static bool IsHeadingContinuation(TextLine line, TextLine previous, List<Column> columns)
        {
            if (line.Page != previous.Page || previous.Y - line.Y > 20 || line.Cells.Count == 0)
            {
                return false;
            }
            foreach (var cell in line.Cells)
            {
                if (cell.Text.Any(char.IsDigit) || !columns.Any(c => Overlap(cell.X0, cell.X1, c.X0, c.X1) > 0))
                {
                    return false;
                }
            }
            return true;
        }

        private static PdfTable BuildTable(List<TextLine> lines)
        {
            // the heading line: at least 3 cells, at least 2 of them with a typical heading word
            int headingIndex = -1;
            for (int i = 0; i < lines.Count; i++)
            {
                var cells = lines[i].Cells;
                if (cells.Count >= 3 && cells.Count(c => HeadingWords.IsMatch(Heading(c.Text))) >= 2)
                {
                    headingIndex = i;
                    break;
                }
            }
            if (headingIndex < 0)
            {
                return null;
            }

            var headingLine = lines[headingIndex];
            var columns = headingLine.Cells.Select(c => new Column { Text = Heading(c.Text), X0 = c.X0, X1 = c.X1 }).ToList();
            var firstLineHeadings = columns.Select(c => c.Text).ToList();
            bool serial = SerialHeading.IsMatch(columns[0].Text);

            // a heading of several lines (Sl. / No.) is joined into one
            int next = headingIndex + 1;
            if (serial)
            {
                var above = headingLine;
                while (next < lines.Count && next < headingIndex + 4 && IsHeadingContinuation(lines[next], above, columns))
                {
                    foreach (var cell in lines[next].Cells)
                    {
                        int best = 0;
                        double bestOverlap = double.MinValue;
                        for (int c = 0; c < columns.Count; c++)
                        {
                            double overlap = Overlap(cell.X0, cell.X1, columns[c].X0, columns[c].X1);
                            if (overlap > bestOverlap)
                            {
                                bestOverlap = overlap;
                                best = c;
                            }
                        }
                        columns[best].Text = (columns[best].Text + " " + Clean(cell.Text)).Trim();
                        columns[best].X0 = Math.Min(columns[best].X0, cell.X0);
                        columns[best].X1 = Math.Max(columns[best].X1, cell.X1);
                    }
                    above = lines[next];
                    next++;
                }
                serial = SerialHeading.IsMatch(columns[0].Text);
            }

            var names = columns.Select(c => c.Text).ToArray();
            var descriptionColumns = new List<int>();
            for (int c = 0; c < columns.Count; c++)
            {
                if (DescriptionHeading.IsMatch(columns[c].Text) && !CodeHeading.IsMatch(columns[c].Text))
                {
                    descriptionColumns.Add(c);
                }
            }

            // The lines of every page below the heading. The table may go on over several pages:
            //  - what stands under the table on a page (totals, terms, "Continued ...") is skipped up to the next page
            //  - a page starts with its own header (company name, "Page 2 of 3"): it is skipped until the heading is
            //    printed again or until a line starts with the next serial number
            var body = new List<TextLine>();
            int page = headingLine.Page;
            bool pageEnded = false;
            bool awaitingRows = false;          // at the top of a later page, before its first row
            bool headingOnPage = true;
            bool skippingHeading = false;
            TextLine lastHeadingLine = null;
            int lastSerial = 0;
            var pageColumns = columns;
            for (int i = next; i < lines.Count; i++)
            {
                var line = lines[i];
                if (line.Page != page)
                {
                    page = line.Page;
                    pageEnded = false;
                    awaitingRows = true;
                    headingOnPage = false;
                    skippingHeading = false;
                    pageColumns = columns;
                }
                if (pageEnded || line.Cells.Count == 0)
                {
                    continue;
                }
                var texts = line.Cells.Select(c => Clean(c.Text)).ToList();

                // the heading again at the top of a page (and the lines that go on with it); its position may differ
                if (IsRepeatedHeading(texts, firstLineHeadings))
                {
                    skippingHeading = true;
                    headingOnPage = true;
                    lastHeadingLine = line;
                    if (line.Cells.Count == columns.Count)
                    {
                        pageColumns = new List<Column>();
                        for (int c = 0; c < columns.Count; c++)
                        {
                            pageColumns.Add(new Column { Text = columns[c].Text, X0 = line.Cells[c].X0, X1 = line.Cells[c].X1 });
                        }
                    }
                    continue;
                }
                if (skippingHeading && IsHeadingContinuation(line, lastHeadingLine, columns))
                {
                    if (!ReferenceEquals(pageColumns, columns))
                    {
                        foreach (var cell in line.Cells)
                        {
                            int best = 0;
                            double bestOverlap = double.MinValue;
                            for (int c = 0; c < pageColumns.Count; c++)
                            {
                                double overlap = Overlap(cell.X0, cell.X1, pageColumns[c].X0, pageColumns[c].X1);
                                if (overlap > bestOverlap)
                                {
                                    bestOverlap = overlap;
                                    best = c;
                                }
                            }
                            pageColumns[best].X0 = Math.Min(pageColumns[best].X0, cell.X0);
                            pageColumns[best].X1 = Math.Max(pageColumns[best].X1, cell.X1);
                        }
                    }
                    lastHeadingLine = line;
                    continue;
                }
                skippingHeading = false;

                if (texts.Any(t => SubTotal.IsMatch(t)))
                {
                    continue;
                }

                if (serial)
                {
                    bool atLeft = line.Cells[0].X0 <= columns[0].X1 + 15;
                    bool total = false;
                    if (texts.Count <= 3)
                    {
                        for (int k = 0; k < line.Cells.Count && !total; k++)
                        {
                            var cell = line.Cells[k];
                            // "Total Value : 3911.70" inside a description is part of the row; "TOTAL :" beside the amounts ends the table
                            if (TotalWord.IsMatch(texts[k]) &&
                                !descriptionColumns.Any(c => Overlap(cell.X0, cell.X1, columns[c].X0, columns[c].X1) > 0))
                            {
                                total = true;
                            }
                        }
                    }
                    if ((atLeft && EndOfTableAtLeft.IsMatch(texts[0])) || total)
                    {
                        pageEnded = true;
                        continue;
                    }
                }
                else if (EndOfTable.IsMatch(texts[0]) || (texts.Count <= 3 && texts.Any(t => TotalWord.IsMatch(t))))
                {
                    pageEnded = true;
                    continue;
                }

                line.Row = PutInColumns(line, pageColumns);
                line.Filled = new List<int>();
                for (int c = 0; c < columns.Count; c++)
                {
                    if (line.Row[c].Length > 0)
                    {
                        line.Filled.Add(c);
                    }
                }

                if (awaitingRows)
                {
                    if (serial)
                    {
                        if (!SerialNumber.IsMatch(line.Row[0]))
                        {
                            continue;
                        }
                        // without the heading, only the next number in the series (or a new series) starts the rows,
                        // so a numbered list of terms on the last page is not taken for the table
                        int number = SerialValue(line.Row[0]);
                        if (!headingOnPage && !((number == lastSerial + 1 || number == 1) && line.Filled.Count >= 3))
                        {
                            continue;
                        }
                    }
                    else if (!headingOnPage)
                    {
                        continue;
                    }
                    awaitingRows = false;
                }
                if (serial && SerialNumber.IsMatch(line.Row[0]))
                {
                    lastSerial = SerialValue(line.Row[0]);
                }
                body.Add(line);
            }

            var rows = serial ? RowsBySerialNumber(body) : RowsByLayout(body);
            if (serial)
            {
                MakeSerialContinuous(rows);
            }
            return rows.Count == 0 ? null : new PdfTable { Columns = names, Rows = rows };
        }

        private static int SerialValue(string text)
        {
            var match = Regex.Match(text ?? "", @"\d+");
            int value;
            return match.Success && int.TryParse(match.Value, out value) ? value : 0;
        }

        // When every page starts again at 1, the numbers are made continuous: 1, 2, 3 ... over the whole table.
        private static void MakeSerialContinuous(List<string[]> rows)
        {
            bool increasing = true;
            for (int i = 1; i < rows.Count; i++)
            {
                if (SerialValue(rows[i][0]) <= SerialValue(rows[i - 1][0]))
                {
                    increasing = false;
                    break;
                }
            }
            if (!increasing)
            {
                for (int i = 0; i < rows.Count; i++)
                {
                    rows[i][0] = (i + 1).ToString();
                }
            }
        }

        // The first column is a serial number: a number there starts a row, every other line belongs to the row above.
        private static List<string[]> RowsBySerialNumber(List<TextLine> body)
        {
            var rows = new List<string[]>();
            foreach (var line in body)
            {
                if (SerialNumber.IsMatch(line.Row[0]))
                {
                    rows.Add((string[])line.Row.Clone());
                }
                else if (rows.Count > 0)
                {
                    var row = rows[rows.Count - 1];
                    for (int c = 0; c < row.Length; c++)
                    {
                        if (line.Row[c].Length > 0)
                        {
                            row[c] = Join(row[c], line.Row[c]);
                        }
                    }
                }
            }
            return rows;
        }

        // Text of a wrapped line goes under the text above it; a number cut in two ("33052." and "50") is joined again.
        private static string Join(string above, string below)
        {
            if (above.Length == 0)
            {
                return below;
            }
            if (Regex.IsMatch(above, @"\d[.,]$") && Regex.IsMatch(below, @"^\d"))
            {
                return above + below;
            }
            return above + "\n" + below;
        }

        // No serial number column: a line with two or more cells starts a row; a line with a single cell right
        // under a row is a wrapped line of that row.
        private static List<string[]> RowsByLayout(List<TextLine> body)
        {
            // how close a wrapped line is to the line above it: the smallest distance between two lines of the table
            double smallestGap = double.MaxValue;
            for (int i = 1; i < body.Count; i++)
            {
                if (body[i - 1].Page != body[i].Page)
                {
                    continue;
                }
                double gap = body[i - 1].Y - body[i].Y;
                if (gap >= 3 && gap < smallestGap)
                {
                    smallestGap = gap;
                }
            }
            double continuationGap = smallestGap == double.MaxValue ? 14 : 1.25 * smallestGap;

            var rows = new List<string[]>();
            TextLine previous = null;
            foreach (var line in body)
            {
                if (line.Filled.Count >= 2)
                {
                    rows.Add((string[])line.Row.Clone());
                    line.RowIndex = rows.Count - 1;
                    previous = line;
                }
                else if (line.Filled.Count == 1 && previous != null && line.Filled[0] != 0 &&
                         previous.Page == line.Page && previous.Y - line.Y <= continuationGap)
                {
                    int column = line.Filled[0];
                    var row = rows[previous.RowIndex];
                    row[column] = (row[column] + " " + line.Row[column]).Trim();
                    previous.Y = line.Y;
                }
            }
            return rows;
        }

        // Puts every cell of a line in the column whose heading it lies under.
        //  - a cell under one heading goes to that column
        //  - a cell reaching under two or more headings is split into its words, each word going to the nearer column
        //  - a cell under no heading (a number on the right of a "Quantity" heading) goes to the nearest column
        //    that has nothing on this line yet
        private static string[] PutInColumns(TextLine line, List<Column> columns)
        {
            int count = columns.Count;
            var row = new string[count];
            for (int i = 0; i < count; i++)
            {
                row[i] = "";
            }

            var unplaced = new List<Cell>();
            foreach (var cell in line.Cells)
            {
                var under = new List<int>();
                for (int c = 0; c < count; c++)
                {
                    if (Overlap(cell.X0, cell.X1, columns[c].X0, columns[c].X1) > 0)
                    {
                        under.Add(c);
                    }
                }

                if (under.Count == 1)
                {
                    row[under[0]] = (row[under[0]] + " " + Clean(cell.Text)).Trim();
                }
                else if (under.Count >= 2)
                {
                    under.Sort((a, b) => columns[a].X0.CompareTo(columns[b].X0));
                    foreach (var word in cell.Words)
                    {
                        double middle = (word.X0 + word.X1) / 2;
                        int pick = under[0];
                        for (int k = 1; k < under.Count; k++)
                        {
                            double boundary = (columns[under[k - 1]].X1 + columns[under[k]].X0) / 2;
                            if (middle >= boundary)
                            {
                                pick = under[k];
                            }
                        }
                        row[pick] = (row[pick] + " " + Clean(word.Text)).Trim();
                    }
                }
                else
                {
                    unplaced.Add(cell);
                }
            }

            foreach (var cell in unplaced)
            {
                int best = -1;
                double bestDistance = double.MaxValue;
                for (int pass = 0; pass < 2 && best < 0; pass++)
                {
                    for (int c = 0; c < count; c++)
                    {
                        if (pass == 0 && row[c].Length > 0)
                        {
                            continue;
                        }
                        double distance = Math.Max(0, Math.Max(columns[c].X0 - cell.X1, cell.X0 - columns[c].X1));
                        if (distance < bestDistance)
                        {
                            bestDistance = distance;
                            best = c;
                        }
                    }
                }
                row[best] = (row[best] + " " + Clean(cell.Text)).Trim();
            }
            return row;
        }

        // The headings printed again at the top of the next page.
        private static bool IsRepeatedHeading(List<string> texts, List<string> columns)
        {
            if (texts.Count < columns.Count / 2)
            {
                return false;
            }
            int same = 0;
            foreach (var text in texts)
            {
                if (columns.Any(c => string.Equals(c, Heading(text), StringComparison.OrdinalIgnoreCase)))
                {
                    same++;
                }
            }
            return same >= Math.Max(2, columns.Count / 2);
        }

        private static string Clean(string text)
        {
            // the unit separator is used to store the cells in the database
            return Regex.Replace((text ?? "").Replace('\u001F', ' '), @"\s+", " ").Trim();
        }
    }
}
