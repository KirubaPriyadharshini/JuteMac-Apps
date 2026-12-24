using System;
using System.Collections.Generic;
using System.Linq;

namespace JuteMac_Apps
{
    // Writes several purchase order numbers the short way:
    //   HO/2627/001 and HO/2627/002  ->  HO/2627/001,002
    // Numbers with another beginning are written after it: "HO/2627/001,002, GN/2526/01651".
    public static class PoNumberText
    {
        public static string Combine(IEnumerable<string> numbers)
        {
            var groups = new List<KeyValuePair<string, List<string>>>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var raw in numbers ?? Enumerable.Empty<string>())
            {
                string number = (raw ?? "").Trim();
                if (number.Length == 0 || !seen.Add(number))
                {
                    continue;
                }
                int slash = number.LastIndexOf('/');
                string prefix = slash > 0 && slash < number.Length - 1 ? number.Substring(0, slash) : null;
                string tail = prefix == null ? number : number.Substring(slash + 1);

                var group = prefix == null ? default(KeyValuePair<string, List<string>>)
                                           : groups.FirstOrDefault(g => g.Key != null && string.Equals(g.Key, prefix, StringComparison.OrdinalIgnoreCase));
                if (prefix != null && group.Value != null)
                {
                    group.Value.Add(tail);
                }
                else
                {
                    groups.Add(new KeyValuePair<string, List<string>>(prefix, new List<string> { tail }));
                }
            }

            var parts = new List<string>();
            foreach (var g in groups)
            {
                if (g.Key == null)
                {
                    parts.Add(g.Value[0]);
                }
                else
                {
                    var tails = g.Value.OrderBy(t => t, StringComparer.OrdinalIgnoreCase);
                    parts.Add(g.Key + "/" + string.Join(", ", tails));
                }
            }
            return string.Join(", ", parts);
        }

        // For a text that may hold several numbers ("HO/2627/001, HO/2627/002"): the same, in the short way.
        public static string CombineText(string text)
        {
            return Combine((text ?? "").Split(new[] { ',', ';', '\n' }, StringSplitOptions.RemoveEmptyEntries));
        }
    }
}
