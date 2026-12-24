using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace JuteMac_Apps
{
    // Finds the purchase order number in the text of a purchase order PDF, for example
    //   "Purchase Order No. : GN/2526/01651"   or   "P O No. : HO/26-27/1131".
    public static class PoNumberFinder
    {
        private const string Value = @"([A-Z0-9][A-Z0-9._\-]*(?:\s*/\s*[A-Z0-9._\-]+)*)";

        private static readonly Regex[] Patterns =
        {
            new Regex(@"purchase\s*order\s*(?:no|number|num|#)\b\.?\s*[:\-]?\s*" + Value, RegexOptions.IgnoreCase),
            new Regex(@"\bp\s*\.?\s*o\s*\.?\s*(?:no|number|num|#)\b\.?\s*[:\-]?\s*" + Value, RegexOptions.IgnoreCase),
            new Regex(@"\border\s*(?:no|number|num|#)\b\.?\s*[:\-]?\s*" + Value, RegexOptions.IgnoreCase)
        };

        // The number of the PDF, or an empty text when none is found (the user can type it).
        public static string FromPdf(string path)
        {
            try
            {
                return FromLines(PdfTableReader.ReadAllText(path));
            }
            catch
            {
                return "";
            }
        }

        public static string FromLines(IEnumerable<string> lines)
        {
            var list = new List<string>(lines);
            foreach (var pattern in Patterns)
            {
                foreach (var line in list)
                {
                    foreach (Match m in pattern.Matches(line))
                    {
                        string value = Regex.Replace(m.Groups[1].Value, @"\s*/\s*", "/").Trim('.', '-', '_', ' ');
                        if (Regex.IsMatch(value, @"\d"))
                        {
                            return value;
                        }
                    }
                }
            }
            return "";
        }
    }
}
