using System;
using System.IO;

namespace JuteMac_Apps
{
    // Folders and files are saved in the database relative to the application's folders (for example "Client\order.pdf" or
    // "26-27\007"), and the full path is made again when they are read. So the application folder can be moved or renamed,
    // and paths saved earlier as "C:\JuteMac\Invoice\..." still work.
    public static class AppPaths
    {
        public const string ManualPrefix = "manual:";

        private static string Marker(string rootName) { return Path.DirectorySeparatorChar + rootName + Path.DirectorySeparatorChar; }

        // Full path -> the part after the root folder (what goes into the database).
        public static string ToStored(string path, string rootName, string root)
        {
            if (string.IsNullOrEmpty(path)) return "";
            if (path.StartsWith(ManualPrefix, StringComparison.Ordinal) || !Path.IsPathRooted(path)) return path;
            string r = root.TrimEnd('\\', '/');
            if (string.Equals(path.TrimEnd('\\', '/'), r, StringComparison.OrdinalIgnoreCase)) return "";
            if (path.StartsWith(r + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return path.Substring(r.Length + 1);
            string marker = Marker(rootName);
            int i = path.IndexOf(marker, StringComparison.OrdinalIgnoreCase);       // an old path such as C:\JuteMac\Invoice\26-27\007
            return i >= 0 ? path.Substring(i + marker.Length) : path;
        }

        // What is in the database -> the full path under the root folder the application uses now.
        public static string Resolve(string stored, string rootName, string root)
        {
            if (string.IsNullOrEmpty(stored)) return "";
            if (stored.StartsWith(ManualPrefix, StringComparison.Ordinal)) return stored;
            if (!Path.IsPathRooted(stored)) return Path.Combine(root, stored);
            string r = root.TrimEnd('\\', '/');
            if (stored.StartsWith(r + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return stored;
            string marker = Marker(rootName);
            int i = stored.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            return i >= 0 ? Path.Combine(root, stored.Substring(i + marker.Length)) : stored;
        }

        public static string PoStored(string path) { return ToStored(path, "Purchase Order", PurchaseOrderView.RootFolder); }
        public static string PoFull(string stored) { return Resolve(stored, "Purchase Order", PurchaseOrderView.RootFolder); }
        public static string InvoiceStored(string path) { return ToStored(path, "Invoice", InvoiceFiles.RootFolder); }
        public static string InvoiceFull(string stored) { return Resolve(stored, "Invoice", InvoiceFiles.RootFolder); }
    }
}
