using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using iTextSharp.text;
using iTextSharp.text.pdf;

namespace JuteMac_Apps
{
    // One purchase order found inside a PDF: its number and the pages (1-based) that belong to it.
    public class PoPart
    {
        public string PoNumber { get; set; }
        public List<int> Pages { get; set; }
    }

    // A PDF of several pages can hold the sheets of different purchase orders. The purchase order number of every page is read;
    // a page without a number (the next page of the same order) goes with the page before it.
    public static class PoPdfSplitter
    {
        // The purchase orders of the PDF, in the order of their first page. One part only means nothing to split.
        public static List<PoPart> FindParts(string path)
        {
            var pages = PdfTableReader.ReadPageTexts(path);
            var parts = new List<PoPart>();
            PoPart current = null;
            for (int i = 0; i < pages.Count; i++)
            {
                string number = PoNumberFinder.FromLines(pages[i]);
                if (number.Length > 0)
                {
                    current = parts.FirstOrDefault(p => string.Equals(p.PoNumber, number, StringComparison.OrdinalIgnoreCase));
                    if (current == null)
                    {
                        current = new PoPart { PoNumber = number, Pages = new List<int>() };
                        parts.Add(current);
                    }
                }
                else if (current == null)
                {
                    // pages before the first number: they wait for it
                    current = new PoPart { PoNumber = "", Pages = new List<int>() };
                    parts.Add(current);
                }
                current.Pages.Add(i + 1);
            }
            // pages that came before any number belong to the first numbered order
            if (parts.Count > 1 && parts[0].PoNumber.Length == 0)
            {
                parts[1].Pages.InsertRange(0, parts[0].Pages);
                parts.RemoveAt(0);
            }
            return parts;
        }

        // Writes the pages of the part to a new PDF file.
        public static void Save(string source, PoPart part, string target)
        {
            var reader = new PdfReader(source);
            try
            {
                var document = new Document();
                using (var stream = new FileStream(target, FileMode.Create, FileAccess.Write))
                {
                    var copy = new PdfCopy(document, stream);
                    document.Open();
                    foreach (int page in part.Pages)
                    {
                        copy.AddPage(copy.GetImportedPage(reader, page));
                    }
                    document.Close();
                }
            }
            finally
            {
                reader.Close();
            }
        }
    }
}
