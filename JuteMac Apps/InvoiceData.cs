using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace JuteMac_Apps
{
    // The financial year runs from 1 April to 31 March. It is written 26-27 (yy1-yy2) for April 2026 to March 2027.
    public static class FinancialYear
    {
        private static string Two(int year) { return (year % 100).ToString("D2", CultureInfo.InvariantCulture); }

        public static int StartYear(DateTime date) { return date.Month >= 4 ? date.Year : date.Year - 1; }

        public static string Of(DateTime date)
        {
            int start = StartYear(date);
            return Two(start) + "-" + Two(start + 1);
        }

        public static string Yy1(string finYear) { return (finYear ?? "").Length >= 2 ? finYear.Substring(0, 2) : ""; }
        public static string Yy2(string finYear) { return (finYear ?? "").Length >= 5 ? finYear.Substring(3, 2) : ""; }
    }

    // One invoice. It can hold items of several purchase orders, and a purchase order can be in several invoices.
    public class Invoice
    {
        public long Id { get; set; }
        public int InvoiceNo { get; set; }          // 1, 2, 3 ... shown as 001, 002, 003; starts again at 1 in every financial year
        private string finYear;
        // the financial year of the invoice date, for example 26-27
        public string FinYear
        {
            get { return string.IsNullOrEmpty(finYear) ? FinancialYear.Of(InvoiceDate) : finYear; }
            set { finYear = value; }
        }
        public int DcNo { get; set; }               // delivery challan number, same format
        public string ClientCode { get; set; }
        public string ClientName { get; set; }
        public DateTime InvoiceDate { get; set; }
        public string OrderNos { get; set; }        // text for "Order Ref" / "Your Order No"
        public string PackingDetails { get; set; }
        public string TransporterName { get; set; }
        public string LrNo { get; set; }
        public string VehicleNo { get; set; }
        public string PermitNo { get; set; }
        public double IgstPercent { get; set; }
        public double CourierCharges { get; set; }  // after the tax: no GST on it, but it is in the final total
        public double RoundOff { get; set; }        // typed over the final total (rounding), can be negative
        public string Folder { get; set; }
        public string CreatedOn { get; set; }
        public List<InvoiceLine> Lines { get; set; }

        public Invoice()
        {
            ClientCode = "";
            ClientName = "";
            InvoiceDate = DateTime.Today;
            OrderNos = "";
            PackingDetails = "";
            TransporterName = "";
            LrNo = "";
            VehicleNo = "";
            PermitNo = "";
            IgstPercent = 18;
            Folder = "";
            CreatedOn = "";
            Lines = new List<InvoiceLine>();
        }

        public string InvoiceNoText { get { return InvoiceNo.ToString("D3", CultureInfo.InvariantCulture); } }
        public string DcNoText { get { return DcNo.ToString("D3", CultureInfo.InvariantCulture); } }
        public string InvoiceRefText { get { return InvoiceNoText + "/" + FinYear; } }     // 007/26-27

        public double Subtotal { get { return Lines.Sum(l => l.Amount); } }
        public double Tax { get { return Math.Round(Subtotal * IgstPercent / 100.0, 2); } }
        // the total before the round off: items + IGST (on the items only) + courier charges
        public double TotalBeforeRoundOff { get { return Math.Round(Subtotal + Tax + CourierCharges, 2); } }
        public double Total { get { return Math.Round(TotalBeforeRoundOff + RoundOff, 2); } }
    }

    // One row of the invoice. A row made from purchase orders remembers which purchase order items it covers.
    public class InvoiceLine
    {
        public long Id { get; set; }
        public string ItemCode { get; set; }
        public string Description { get; set; }
        public string Hsn { get; set; }
        public double Qty { get; set; }
        public double UnitPrice { get; set; }               // the rate before the discount
        public double DiscountPercent { get; set; }         // taken off the rate
        public string CaseNo { get; set; }                  // the packing case this item is in (for the packing list)
        public string OrderNos { get; set; }                // purchase orders of this row (for the packing list)
        public double MaxQty { get; set; }                  // most that can be invoiced (rows from purchase orders); 0 = no limit
        public List<InvoiceSource> Sources { get; set; }

        public InvoiceLine()
        {
            ItemCode = "";
            Description = "";
            Hsn = "";
            CaseNo = "";
            OrderNos = "";
            Sources = new List<InvoiceSource>();
        }

        // the rate after the discount: this is the rate printed in the invoice, so quantity x rate = amount
        public double NetPrice { get { return Math.Round(UnitPrice * (1 - DiscountPercent / 100.0), 2); } }

        public double Amount { get { return Math.Round(Qty * NetPrice, 2); } }
    }

    public class InvoiceSource
    {
        public long PoItemId { get; set; }
        public long PoId { get; set; }
        public string PoName { get; set; }
        public double Qty { get; set; }                     // what the purchase order item can give (Available) or gives (saved)
    }

    // A dispatched purchase order item that is not invoiced yet.
    public class AvailablePoItem
    {
        public long PoItemId { get; set; }
        public long PoId { get; set; }
        public string PoName { get; set; }
        public string ItemCode { get; set; }
        public string Description { get; set; }
        public string Hsn { get; set; }
        public double Qty { get; set; }                     // the dispatched quantity
        public double UnitPrice { get; set; }
    }

    public class InvoiceListRow
    {
        public long Id { get; set; }
        public string InvoiceNoText { get; set; }
        public string DcNoText { get; set; }
        public string FinYear { get; set; }
        public string InvoiceRefText { get { return InvoiceNoText + "/" + FinYear; } }
        public string DcRefText { get { return DcNoText + "/" + FinYear; } }
        public string ClientName { get; set; }
        public string InvoiceDate { get; set; }
        public string OrderNos { get; set; }
        public double Total { get; set; }
        public double Paid { get; set; }
        public string Folder { get; set; }
        public bool IsRecord { get; set; }          // an old invoice that was only recorded (no lines)
        public double Balance { get { return Math.Round(Total - Paid, 2); } }
    }

    // A purchase order of a client, for choosing the orders of an old invoice.
    public class PoChoice
    {
        public long Id { get; set; }
        public string Name { get; set; }
        public override string ToString() { return Name; }
    }

    // A payment received for an invoice. Each one is also an income line of the expense tracker.
    public class InvoicePayment
    {
        public long Id { get; set; }
        public long InvoiceId { get; set; }
        public DateTime PayDate { get; set; }
        public double Amount { get; set; }
        public string PayMode { get; set; }
        public string RefId { get; set; }
        public string Note { get; set; }
        public long ExpenseId { get; set; }

        public InvoicePayment()
        {
            PayDate = DateTime.Today;
            PayMode = ExpenseRepository.Cash;
            RefId = "";
            Note = "";
        }
    }

    // Reads the useful values (code, description, HSN, unit price, quantity) out of the cells of a purchase order row.
    public static class PoFields
    {
        public static int Find(string[] columns, string pattern, int skip)
        {
            for (int i = 0; i < columns.Length; i++)
            {
                if (i != skip && Regex.IsMatch(columns[i] ?? "", pattern, RegexOptions.IgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        public static int CodeColumn(string[] c) { return Find(c, @"^(?!.*hsn).*(part|code|item\s*no)", -1); }

        public static int DescriptionColumn(string[] c) { return Find(c, @"(description|particular|product|material|item)", CodeColumn(c)); }

        public static int HsnColumn(string[] c) { return Find(c, @"hsn", -1); }

        public static int PriceColumn(string[] c)
        {
            for (int i = 0; i < c.Length; i++)
            {
                var h = c[i] ?? "";
                if (Regex.IsMatch(h, @"(unit\s*price|unit\s*rate|rate|price)", RegexOptions.IgnoreCase) &&
                    !Regex.IsMatch(h, @"(amount|total|value)", RegexOptions.IgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        public static int QtyColumn(string[] c)
        {
            for (int i = 0; i < c.Length; i++)
            {
                var h = c[i] ?? "";
                if (Regex.IsMatch(h, @"(qty|quantity|qnty)", RegexOptions.IgnoreCase) &&
                    !Regex.IsMatch(h, @"(completed|pending|balance)", RegexOptions.IgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        public static string Cell(string[] cells, int index)
        {
            return index >= 0 && index < cells.Length ? (cells[index] ?? "").Trim() : "";
        }

        // Several lines of a description are kept, written one under the other.
        public static string Clean(string text)
        {
            var lines = (text ?? "").Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0);
            return string.Join("\n", lines);
        }

        public static string FormatQty(double qty)
        {
            return qty.ToString("0.####", CultureInfo.InvariantCulture);
        }
    }

    // Writes an amount in words the Indian way (lakh, crore).
    public static class NumberWords
    {
        private static readonly string[] Ones =
        {
            "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve",
            "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"
        };
        private static readonly string[] Tens = { "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety" };

        private static string Below100(long n)
        {
            return n < 20 ? Ones[n] : Tens[n / 10] + (n % 10 > 0 ? " " + Ones[n % 10] : "");
        }

        private static string Below1000(long n)
        {
            var s = new StringBuilder();
            if (n >= 100)
            {
                s.Append(Ones[n / 100]).Append(" Hundred");
                n %= 100;
                if (n > 0) s.Append(" ");
            }
            if (n > 0) s.Append(Below100(n));
            return s.ToString();
        }

        public static string Words(long n)
        {
            if (n == 0) return "Zero";
            var parts = new List<string>();
            long crore = n / 10000000; n %= 10000000;
            long lakh = n / 100000; n %= 100000;
            long thousand = n / 1000; n %= 1000;
            if (crore > 0) parts.Add(Words(crore) + " Crore");
            if (lakh > 0) parts.Add(Below100(lakh) + " Lakh");
            if (thousand > 0) parts.Add(Below100(thousand) + " Thousand");
            if (n > 0) parts.Add(Below1000(n));
            return string.Join(" ", parts);
        }

        // 12345.5 -> "Rupees Twelve Thousand Three Hundred Forty Five and Fifty Paise Only"
        public static string Rupees(double amount)
        {
            long rupees = (long)Math.Floor(amount + 1e-9);
            long paise = (long)Math.Round((amount - rupees) * 100.0);
            if (paise >= 100) { rupees++; paise -= 100; }
            var text = "Rupees " + Words(rupees);
            if (paise > 0) text += " and " + Below100(paise) + " Paise";
            return text + " Only";
        }
    }

    // All database access for invoices, in the application's one database file (SpareList.db).
    public class InvoiceRepository
    {
        // The numbers are only unique inside a financial year (index on FinYear + number, made after the upgrade below).
        private const string InvoiceColumnsSql = @"
    Id              INTEGER PRIMARY KEY AUTOINCREMENT,
    InvoiceNo       INTEGER NOT NULL,
    DcNo            INTEGER NOT NULL,
    FinYear         TEXT NOT NULL DEFAULT '',
    ClientCode      TEXT NOT NULL DEFAULT '',
    ClientName      TEXT NOT NULL DEFAULT '',
    InvoiceDate     TEXT NOT NULL,
    OrderNos        TEXT NOT NULL DEFAULT '',
    PackingDetails  TEXT NOT NULL DEFAULT '',
    TransporterName TEXT NOT NULL DEFAULT '',
    LrNo            TEXT NOT NULL DEFAULT '',
    VehicleNo       TEXT NOT NULL DEFAULT '',
    PermitNo        TEXT NOT NULL DEFAULT '',
    IgstPercent     REAL NOT NULL DEFAULT 18,
    Subtotal        REAL NOT NULL DEFAULT 0,
    Tax             REAL NOT NULL DEFAULT 0,
    Total           REAL NOT NULL DEFAULT 0,
    Folder          TEXT NOT NULL DEFAULT '',
    CreatedOn       TEXT NOT NULL,
    IsRecord        INTEGER NOT NULL DEFAULT 0,
    CourierCharges  REAL NOT NULL DEFAULT 0,
    RoundOff        REAL NOT NULL DEFAULT 0
";

        private const string CreateTablesSql = "CREATE TABLE IF NOT EXISTS Invoice (" + InvoiceColumnsSql + @");
CREATE TABLE IF NOT EXISTS InvoiceLine (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    InvoiceId   INTEGER NOT NULL REFERENCES Invoice (Id) ON DELETE CASCADE,
    LineNo      INTEGER NOT NULL,
    ItemCode    TEXT NOT NULL DEFAULT '',
    Description TEXT NOT NULL DEFAULT '',
    Hsn         TEXT NOT NULL DEFAULT '',
    Qty         REAL NOT NULL,
    UnitPrice   REAL NOT NULL,
    Discount    REAL NOT NULL DEFAULT 0,
    CaseNo      TEXT NOT NULL DEFAULT '',
    Amount      REAL NOT NULL,
    OrderNos    TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS IX_InvoiceLine_Invoice ON InvoiceLine (InvoiceId);
CREATE TABLE IF NOT EXISTS InvoiceLineSource (
    Id         INTEGER PRIMARY KEY AUTOINCREMENT,
    InvoiceId  INTEGER NOT NULL REFERENCES Invoice (Id) ON DELETE CASCADE,
    LineId     INTEGER NOT NULL REFERENCES InvoiceLine (Id) ON DELETE CASCADE,
    PoId       INTEGER NOT NULL,
    PoItemId   INTEGER NOT NULL,
    Qty        REAL NOT NULL
);
CREATE INDEX IF NOT EXISTS IX_InvoiceLineSource_Po ON InvoiceLineSource (PoId);
CREATE INDEX IF NOT EXISTS IX_InvoiceLineSource_Invoice ON InvoiceLineSource (InvoiceId);
CREATE TABLE IF NOT EXISTS InvoicePayment (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    InvoiceId INTEGER NOT NULL REFERENCES Invoice (Id) ON DELETE CASCADE,
    PayDate   TEXT NOT NULL,
    Amount    REAL NOT NULL CHECK (Amount > 0),
    PayMode   TEXT NOT NULL DEFAULT 'Cash',
    RefId     TEXT NOT NULL DEFAULT '',
    Note      TEXT NOT NULL DEFAULT '',
    ExpenseId INTEGER NOT NULL DEFAULT 0,
    CreatedOn TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS IX_InvoicePayment_Invoice ON InvoicePayment (InvoiceId);
CREATE TABLE IF NOT EXISTS InvoicePo (
    InvoiceId INTEGER NOT NULL REFERENCES Invoice (Id) ON DELETE CASCADE,
    PoId      INTEGER NOT NULL,
    PRIMARY KEY (InvoiceId, PoId)
);";

        private static string ConnectionString
        {
            get { return "Data Source=" + SpareListRepository.DbPath + ";Version=3;Foreign Keys=True;"; }
        }

        public void EnsureDatabase()
        {
            new PurchaseOrderRepository().EnsureDatabase();
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand(CreateTablesSql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
                // additive changes to the purchase order items: which invoice an item went into, and where a split item came from
                AddColumnIfMissing(conn, "PurchaseOrderItem", "InvoiceId", "INTEGER");
                AddColumnIfMissing(conn, "PurchaseOrderItem", "SplitFromId", "INTEGER");
                // an old invoice that was only recorded (it has no lines)
                AddColumnIfMissing(conn, "Invoice", "IsRecord", "INTEGER NOT NULL DEFAULT 0");
                AddColumnIfMissing(conn, "Invoice", "CourierCharges", "REAL NOT NULL DEFAULT 0");
                AddColumnIfMissing(conn, "Invoice", "RoundOff", "REAL NOT NULL DEFAULT 0");
                AddColumnIfMissing(conn, "InvoiceLine", "Discount", "REAL NOT NULL DEFAULT 0");
                AddColumnIfMissing(conn, "InvoiceLine", "CaseNo", "TEXT NOT NULL DEFAULT ''");
                UpgradeToFinancialYears(conn);
                // the folders are kept relative to the Invoice folder (older rows hold the full path)
                var oldFolders = new List<KeyValuePair<long, string>>();
                using (var cmd = new SQLiteCommand("SELECT Id, Folder FROM Invoice;", conn))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string stored = reader.GetString(1);
                        string relative = AppPaths.InvoiceStored(stored);
                        if (relative != stored) oldFolders.Add(new KeyValuePair<long, string>(reader.GetInt64(0), relative));
                    }
                }
                foreach (var pair in oldFolders)
                {
                    using (var cmd = new SQLiteCommand("UPDATE Invoice SET Folder = @P WHERE Id = @Id;", conn))
                    {
                        cmd.Parameters.AddWithValue("@P", pair.Value);
                        cmd.Parameters.AddWithValue("@Id", pair.Key);
                        cmd.ExecuteNonQuery();
                    }
                }
            }
        }

        // Invoice numbers start again at 1 in every financial year, so the invoice table gets a FinYear column and the numbers are
        // unique per year (not over all years). An older table (number UNIQUE over all years, no FinYear) is rebuilt once;
        // every invoice gets the financial year of its invoice date. Nothing else changes (ids, lines, payments stay).
        private static void UpgradeToFinancialYears(SQLiteConnection conn)
        {
            bool hasYear;
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('Invoice') WHERE name = 'FinYear';", conn))
            {
                hasYear = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
            string tableSql;
            using (var cmd = new SQLiteCommand("SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'Invoice';", conn))
            {
                tableSql = Convert.ToString(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) ?? "";
            }
            bool oldUnique = tableSql.IndexOf("UNIQUE", StringComparison.OrdinalIgnoreCase) >= 0;

            if (!hasYear || oldUnique)
            {
                // the other tables point to Invoice: the foreign keys are off while it is rebuilt, or the lines would be deleted with it
                using (var off = new SQLiteCommand("PRAGMA foreign_keys = OFF;", conn))
                {
                    off.ExecuteNonQuery();
                }
                try
                {
                    using (var tx = conn.BeginTransaction())
                    {
                        Exec(conn, tx, "DROP TABLE IF EXISTS Invoice_new;");
                        Exec(conn, tx, "CREATE TABLE Invoice_new (" + InvoiceColumnsSql + ");");
                        var oldColumns = ColumnNames(conn, tx, "Invoice");
                        var common = ColumnNames(conn, tx, "Invoice_new").Where(c => oldColumns.Contains(c, StringComparer.OrdinalIgnoreCase)).ToList();
                        string list = string.Join(", ", common);
                        Exec(conn, tx, "INSERT INTO Invoice_new (" + list + ") SELECT " + list + " FROM Invoice;");
                        Exec(conn, tx, "DROP TABLE Invoice;");
                        Exec(conn, tx, "ALTER TABLE Invoice_new RENAME TO Invoice;");
                        tx.Commit();
                    }
                }
                finally
                {
                    using (var on = new SQLiteCommand("PRAGMA foreign_keys = ON;", conn))
                    {
                        on.ExecuteNonQuery();
                    }
                }
            }

            // the financial year of invoices that have none: April to March of the invoice date
            using (var cmd = new SQLiteCommand(@"
UPDATE Invoice SET FinYear =
    CASE WHEN CAST(substr(InvoiceDate, 6, 2) AS INTEGER) >= 4
         THEN substr(InvoiceDate, 3, 2) || '-' || printf('%02d', (CAST(substr(InvoiceDate, 1, 4) AS INTEGER) + 1) % 100)
         ELSE printf('%02d', (CAST(substr(InvoiceDate, 1, 4) AS INTEGER) - 1) % 100) || '-' || substr(InvoiceDate, 3, 2) END
WHERE FinYear = '' OR FinYear IS NULL;", conn))
            {
                cmd.ExecuteNonQuery();
            }
            using (var cmd = new SQLiteCommand(@"
CREATE UNIQUE INDEX IF NOT EXISTS UX_Invoice_Year_No ON Invoice (FinYear, InvoiceNo);
CREATE UNIQUE INDEX IF NOT EXISTS UX_Invoice_Year_Dc ON Invoice (FinYear, DcNo);", conn))
            {
                cmd.ExecuteNonQuery();
            }
        }

        private static void Exec(SQLiteConnection conn, SQLiteTransaction tx, string sql)
        {
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.ExecuteNonQuery();
            }
        }

        private static List<string> ColumnNames(SQLiteConnection conn, SQLiteTransaction tx, string table)
        {
            var names = new List<string>();
            using (var cmd = new SQLiteCommand("SELECT name FROM pragma_table_info('" + table + "');", conn, tx))
            using (var r = cmd.ExecuteReader())
            {
                while (r.Read()) names.Add(r.GetString(0));
            }
            return names;
        }

        private static void AddColumnIfMissing(SQLiteConnection conn, string table, string column, string type)
        {
            bool found = false;
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('" + table + "') WHERE name = @Name;", conn))
            {
                cmd.Parameters.AddWithValue("@Name", column);
                found = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
            if (!found)
            {
                using (var cmd = new SQLiteCommand("ALTER TABLE " + table + " ADD COLUMN " + column + " " + type + ";", conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ---- Numbers ---------------------------------------------------------

        // The next number of the financial year (1 for the first invoice of a year).
        public int NextInvoiceNo(string finYear) { return NextNumber("InvoiceNo", finYear); }

        public int NextDcNo(string finYear) { return NextNumber("DcNo", finYear); }

        // True when an invoice or a delivery challan of the financial year already has this number (the DC number is the invoice number).
        public bool NumberInUse(int number, string finYear)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM Invoice WHERE FinYear = @Y AND (InvoiceNo = @N OR DcNo = @N);", conn))
            {
                cmd.Parameters.AddWithValue("@N", number);
                cmd.Parameters.AddWithValue("@Y", finYear ?? "");
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
        }

        private static int NextNumber(string column, string finYear)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT COALESCE(MAX(" + column + "), 0) + 1 FROM Invoice WHERE FinYear = @Y;", conn))
            {
                cmd.Parameters.AddWithValue("@Y", finYear ?? "");
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
            }
        }

        // The financial years that have invoices, newest first, and the current one.
        public List<string> GetFinYears()
        {
            var years = new List<string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT DISTINCT FinYear FROM Invoice WHERE FinYear <> '' ORDER BY FinYear DESC;", conn))
            using (var r = cmd.ExecuteReader())
            {
                while (r.Read()) years.Add(r.GetString(0));
            }
            string current = FinancialYear.Of(DateTime.Today);
            if (!years.Contains(current)) years.Insert(0, current);
            return years.OrderByDescending(y => y, StringComparer.Ordinal).ToList();
        }

        // ---- Items that can be invoiced ---------------------------------------

        // Dispatched items of the client's open purchase orders that are not in an invoice yet.
        public List<AvailablePoItem> GetAvailableItems(string clientCode)
        {
            var result = new List<AvailablePoItem>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT i.Id, i.PoId, p.FileName, p.Columns, i.Cells, i.QtyCompleted, i.OrderedQty, p.PoNumber
FROM PurchaseOrderItem i JOIN PurchaseOrder p ON p.Id = i.PoId
WHERE p.ClientCode = @Client AND i.Status = 'Dispatched' AND i.InvoiceId IS NULL
ORDER BY p.Id, i.RowNo, i.Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Client", clientCode ?? "");
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        var columns = r.GetString(3).Split(PurchaseOrderRepository.Separator);
                        var cells = r.GetString(4).Split(PurchaseOrderRepository.Separator);
                        double qty = r.GetDouble(5);
                        if (qty <= 0 && !r.IsDBNull(6))
                        {
                            qty = r.GetDouble(6);
                        }
                        if (qty <= 0)
                        {
                            continue;
                        }
                        int priceCol = PoFields.PriceColumn(columns);
                        double? price = priceCol >= 0 ? PoRules.ParseQuantity(PoFields.Cell(cells, priceCol)) : null;
                        result.Add(new AvailablePoItem
                        {
                            PoItemId = r.GetInt64(0),
                            PoId = r.GetInt64(1),
                            // the purchase order number of the PDF (or the file name when there is none)
                            PoName = string.IsNullOrWhiteSpace(r.GetString(7)) ? Path.GetFileNameWithoutExtension(r.GetString(2)) : r.GetString(7).Trim(),
                            ItemCode = PoFields.Cell(cells, PoFields.CodeColumn(columns)),
                            Description = PoFields.Clean(PoFields.Cell(cells, PoFields.DescriptionColumn(columns))),
                            Hsn = PoFields.Cell(cells, PoFields.HsnColumn(columns)),
                            Qty = qty,
                            UnitPrice = price ?? 0
                        });
                    }
                }
            }
            return result;
        }

        // ---- Create ------------------------------------------------------------

        // Saves the invoice. Every purchase order item that is invoiced becomes Invoice Generated (Completed once the payment is received). When only a part of an
        // item is invoiced, the item is split: a new Completed row for the invoiced part; the rest stays Dispatched (when
        // some of it is dispatched) or becomes Not Yet Started.
        // Returns the ids of the purchase orders whose items are now all completed.
        public List<long> Create(Invoice inv)
        {
            var finished = new List<long>();
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long invoiceId;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO Invoice (InvoiceNo, DcNo, FinYear, ClientCode, ClientName, InvoiceDate, OrderNos, PackingDetails, TransporterName,
                     LrNo, VehicleNo, PermitNo, IgstPercent, CourierCharges, RoundOff, Subtotal, Tax, Total, Folder, CreatedOn)
VALUES (@No, @Dc, @Year, @ClientCode, @ClientName, @Date, @Orders, @Packing, @Transporter, @Lr, @Vehicle, @Permit, @Igst,
        @Courier, @Round, @Subtotal, @Tax, @Total, @Folder, @Now);
SELECT last_insert_rowid();", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@No", inv.InvoiceNo);
                    cmd.Parameters.AddWithValue("@Dc", inv.DcNo);
                    cmd.Parameters.AddWithValue("@Year", inv.FinYear);
                    cmd.Parameters.AddWithValue("@ClientCode", inv.ClientCode ?? "");
                    cmd.Parameters.AddWithValue("@ClientName", inv.ClientName ?? "");
                    cmd.Parameters.AddWithValue("@Date", inv.InvoiceDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("@Orders", inv.OrderNos ?? "");
                    cmd.Parameters.AddWithValue("@Packing", inv.PackingDetails ?? "");
                    cmd.Parameters.AddWithValue("@Transporter", inv.TransporterName ?? "");
                    cmd.Parameters.AddWithValue("@Lr", inv.LrNo ?? "");
                    cmd.Parameters.AddWithValue("@Vehicle", inv.VehicleNo ?? "");
                    cmd.Parameters.AddWithValue("@Permit", inv.PermitNo ?? "");
                    cmd.Parameters.AddWithValue("@Igst", inv.IgstPercent);
                    cmd.Parameters.AddWithValue("@Courier", inv.CourierCharges);
                    cmd.Parameters.AddWithValue("@Round", inv.RoundOff);
                    cmd.Parameters.AddWithValue("@Subtotal", inv.Subtotal);
                    cmd.Parameters.AddWithValue("@Tax", inv.Tax);
                    cmd.Parameters.AddWithValue("@Total", inv.Total);
                    cmd.Parameters.AddWithValue("@Folder", AppPaths.InvoiceStored(inv.Folder));
                    cmd.Parameters.AddWithValue("@Now", Now());
                    invoiceId = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                inv.Id = invoiceId;

                var touchedPos = new HashSet<long>();
                InsertLines(conn, tx, inv, invoiceId, touchedPos);

                foreach (var poId in touchedPos)
                {
                    using (var cmd = new SQLiteCommand(@"
SELECT COUNT(*), COALESCE(SUM(CASE WHEN Status <> 'Completed' THEN 1 ELSE 0 END), 0)
FROM PurchaseOrderItem WHERE PoId = @Po;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Po", poId);
                        using (var r = cmd.ExecuteReader())
                        {
                            r.Read();
                            if (r.GetInt32(0) > 0 && r.GetInt32(1) == 0)
                            {
                                finished.Add(poId);
                            }
                        }
                    }
                }
                tx.Commit();
            }
            return finished;
        }

        // Takes "take" pieces of one purchase order item into the invoice.
        // The lines of the invoice, and the purchase order items they take from.
        private static void InsertLines(SQLiteConnection conn, SQLiteTransaction tx, Invoice inv, long invoiceId, HashSet<long> touchedPos)
        {
            int lineNo = 1;
            foreach (var line in inv.Lines)
            {
                long lineId;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO InvoiceLine (InvoiceId, LineNo, ItemCode, Description, Hsn, Qty, UnitPrice, Discount, CaseNo, Amount, OrderNos)
VALUES (@Inv, @No, @Code, @Desc, @Hsn, @Qty, @Price, @Disc, @Case, @Amount, @Orders);
SELECT last_insert_rowid();", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Inv", invoiceId);
                    cmd.Parameters.AddWithValue("@No", lineNo++);
                    cmd.Parameters.AddWithValue("@Code", line.ItemCode ?? "");
                    cmd.Parameters.AddWithValue("@Desc", line.Description ?? "");
                    cmd.Parameters.AddWithValue("@Hsn", line.Hsn ?? "");
                    cmd.Parameters.AddWithValue("@Qty", line.Qty);
                    cmd.Parameters.AddWithValue("@Price", line.UnitPrice);
                    cmd.Parameters.AddWithValue("@Disc", line.DiscountPercent);
                    cmd.Parameters.AddWithValue("@Case", (line.CaseNo ?? "").Trim());
                    cmd.Parameters.AddWithValue("@Amount", line.Amount);
                    cmd.Parameters.AddWithValue("@Orders", line.OrderNos ?? "");
                    lineId = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                line.Id = lineId;

                // the invoiced quantity is taken from the purchase order items one after the other
                double left = line.Qty;
                foreach (var src in line.Sources)
                {
                    if (left <= 1e-9)
                    {
                        break;
                    }
                    double take = Math.Min(left, src.Qty);
                    left -= take;
                    InvoiceItem(conn, tx, invoiceId, lineId, src, take, inv.InvoiceRefText);
                    touchedPos.Add(src.PoId);
                }
            }
        }

        private static void InvoiceItem(SQLiteConnection conn, SQLiteTransaction tx, long invoiceId, long lineId,
                                        InvoiceSource src, double take, string invoiceNoText)
        {
            long poId, rowNo;
            string cells, label, columns;
            double completed;
            double? ordered;
            using (var cmd = new SQLiteCommand(@"
SELECT i.PoId, i.RowNo, i.Cells, i.ItemLabel, i.QtyCompleted, i.OrderedQty, p.Columns, i.InvoiceId
FROM PurchaseOrderItem i JOIN PurchaseOrder p ON p.Id = i.PoId WHERE i.Id = @Id;", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Id", src.PoItemId);
                using (var r = cmd.ExecuteReader())
                {
                    if (!r.Read())
                    {
                        throw new InvalidOperationException("A purchase order item of this invoice no longer exists.");
                    }
                    if (!r.IsDBNull(7))
                    {
                        throw new InvalidOperationException("An item of this invoice is already in another invoice. Pick the items again.");
                    }
                    poId = r.GetInt64(0);
                    rowNo = r.GetInt64(1);
                    cells = r.GetString(2);
                    label = r.GetString(3);
                    completed = r.GetDouble(4);
                    ordered = r.IsDBNull(5) ? (double?)null : r.GetDouble(5);
                    columns = r.GetString(6);
                }
            }

            double available = completed > 0 ? completed : (ordered ?? 0);
            if (take > available + 1e-9)
            {
                throw new InvalidOperationException("More is invoiced than was dispatched for: " + label);
            }

            using (var link = new SQLiteCommand(
                "INSERT INTO InvoiceLineSource (InvoiceId, LineId, PoId, PoItemId, Qty) VALUES (@Inv, @Line, @Po, @Item, @Qty);", conn, tx))
            {
                link.Parameters.AddWithValue("@Inv", invoiceId);
                link.Parameters.AddWithValue("@Line", lineId);
                link.Parameters.AddWithValue("@Po", poId);
                link.Parameters.AddWithValue("@Item", src.PoItemId);
                link.Parameters.AddWithValue("@Qty", take);
                link.ExecuteNonQuery();
            }

            // Nothing is left over only when the whole ORDERED quantity is invoiced. Otherwise the row is split:
            // the invoiced part becomes a Completed row, and what is left stays in the original row.
            bool wholeItem = ordered.HasValue && ordered.Value > 0
                ? take >= ordered.Value - 1e-9
                : take >= available - 1e-9;
            // The parts of one item that were invoiced earlier (5 one day, 2 another day) are kept together in ONE Completed row.
            long doneId = 0;
            double doneQty = 0;
            string doneCells = null;
            using (var find = new SQLiteCommand(
                "SELECT Id, QtyCompleted, Cells FROM PurchaseOrderItem WHERE PoId = @Po AND SplitFromId = @Src AND Status = 'Invoice Generated' ORDER BY Id LIMIT 1;", conn, tx))
            {
                find.Parameters.AddWithValue("@Po", poId);
                find.Parameters.AddWithValue("@Src", src.PoItemId);
                using (var r = find.ExecuteReader())
                {
                    if (r.Read())
                    {
                        doneId = r.GetInt64(0);
                        doneQty = r.GetDouble(1);
                        doneCells = r.GetString(2);
                    }
                }
            }
            var qtyColumn = PoFields.QtyColumn(columns.Split(PurchaseOrderRepository.Separator));

            if (wholeItem)
            {
                // the whole (rest of the) item is invoiced
                double totalDone = doneQty + take;
                string finalCells = cells;
                if (doneId > 0 && qtyColumn >= 0)
                {
                    var arr = cells.Split(PurchaseOrderRepository.Separator);
                    if (qtyColumn < arr.Length)
                    {
                        arr[qtyColumn] = PoFields.FormatQty(totalDone);
                        finalCells = string.Join(PurchaseOrderRepository.Separator.ToString(), arr);
                    }
                }
                using (var cmd = new SQLiteCommand(
                    "UPDATE PurchaseOrderItem SET Status = 'Invoice Generated', Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, InvoiceId = @Inv, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Cells", finalCells);
                    cmd.Parameters.AddWithValue("@Ordered", doneId > 0 && ordered.HasValue ? (object)(doneQty + ordered.Value) : (ordered.HasValue ? (object)ordered.Value : DBNull.Value));
                    cmd.Parameters.AddWithValue("@Qty", doneId > 0 ? totalDone : available);
                    cmd.Parameters.AddWithValue("@Inv", invoiceId);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    cmd.Parameters.AddWithValue("@Id", src.PoItemId);
                    cmd.ExecuteNonQuery();
                }
                if (doneId > 0)
                {
                    // the earlier Completed row is now part of this row
                    using (var move = new SQLiteCommand("UPDATE InvoiceLineSource SET PoItemId = @To WHERE PoItemId = @From;", conn, tx))
                    {
                        move.Parameters.AddWithValue("@To", src.PoItemId);
                        move.Parameters.AddWithValue("@From", doneId);
                        move.ExecuteNonQuery();
                    }
                    using (var del = new SQLiteCommand("DELETE FROM PurchaseOrderItem WHERE Id = @Id;", conn, tx))
                    {
                        del.Parameters.AddWithValue("@Id", doneId);
                        del.ExecuteNonQuery();
                    }
                }
                return;
            }

            // Only a part of the ordered quantity is invoiced. The invoiced part becomes a new Completed row; the rest stays in
            // the original row: Dispatched when part of it is already dispatched, otherwise Not Yet Started.
            // (Ordered 6, dispatched 3, invoiced 3: Completed 3 of 3 and Not Yet Started 0 of 3.
            //  Ordered 10, dispatched 5, invoiced 3: Completed 3 of 3 and Dispatched 2 of 7.)
            var cellArray = cells.Split(PurchaseOrderRepository.Separator);
            var colArray = columns.Split(PurchaseOrderRepository.Separator);
            int qtyCol = PoFields.QtyColumn(colArray);

            var invoicedCells = (string[])cellArray.Clone();
            var restCells = (string[])cellArray.Clone();
            double restOrdered = ordered.HasValue ? Math.Max(0, ordered.Value - take) : 0;
            if (qtyCol >= 0 && qtyCol < cellArray.Length)
            {
                invoicedCells[qtyCol] = PoFields.FormatQty(take);
                restCells[qtyCol] = PoFields.FormatQty(restOrdered);
            }
            double restQty = Math.Max(0, available - take);
            string restStatus = restQty > 1e-9 ? "Dispatched" : "Not Yet Started";

            if (doneId > 0)
            {
                // add to the Completed row that is already there
                double newDone = doneQty + take;
                var doneArray = doneCells.Split(PurchaseOrderRepository.Separator);
                if (qtyColumn >= 0 && qtyColumn < doneArray.Length)
                {
                    doneArray[qtyColumn] = PoFields.FormatQty(newDone);
                }
                using (var merge = new SQLiteCommand(
                    "UPDATE PurchaseOrderItem SET Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, InvoiceId = @Inv, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                {
                    merge.Parameters.AddWithValue("@Cells", string.Join(PurchaseOrderRepository.Separator.ToString(), doneArray));
                    merge.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)newDone : DBNull.Value);
                    merge.Parameters.AddWithValue("@Qty", newDone);
                    merge.Parameters.AddWithValue("@Inv", invoiceId);
                    merge.Parameters.AddWithValue("@Now", Now());
                    merge.Parameters.AddWithValue("@Id", doneId);
                    merge.ExecuteNonQuery();
                }
            }
            else
            {
                using (var shift = new SQLiteCommand(
                    "UPDATE PurchaseOrderItem SET RowNo = RowNo + 1 WHERE PoId = @Po AND RowNo > @Row;", conn, tx))
                {
                    shift.Parameters.AddWithValue("@Po", poId);
                    shift.Parameters.AddWithValue("@Row", rowNo);
                    shift.ExecuteNonQuery();
                }
                InsertCompletedRow(conn, tx, poId, rowNo + 1, invoicedCells, label, ordered, take, invoiceId, src.PoItemId);
            }
            using (var upd = new SQLiteCommand(@"
UPDATE PurchaseOrderItem SET Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, Status = @Status, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
            {
                upd.Parameters.AddWithValue("@Status", restStatus);
                upd.Parameters.AddWithValue("@Cells", string.Join(PurchaseOrderRepository.Separator.ToString(), restCells));
                upd.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)restOrdered : DBNull.Value);
                upd.Parameters.AddWithValue("@Qty", restQty);
                upd.Parameters.AddWithValue("@Now", Now());
                upd.Parameters.AddWithValue("@Id", src.PoItemId);
                upd.ExecuteNonQuery();
            }
            using (var history = new SQLiteCommand(@"
INSERT INTO PurchaseOrderQtyHistory (PoId, ItemId, ItemLabel, OldQty, NewQty, StatusAfter, ChangedOn, ChangedBy)
VALUES (@Po, @Item, @Label, @Old, @New, @StatusAfter, @Now, @By);", conn, tx))
            {
                history.Parameters.AddWithValue("@StatusAfter", restStatus);
                history.Parameters.AddWithValue("@Po", poId);
                history.Parameters.AddWithValue("@Item", src.PoItemId);
                history.Parameters.AddWithValue("@Label", label + " (" + PoFields.FormatQty(take) + " split off for invoice " + invoiceNoText + ")");
                history.Parameters.AddWithValue("@Old", available);
                history.Parameters.AddWithValue("@New", restQty);
                history.Parameters.AddWithValue("@Now", Now());
                history.Parameters.AddWithValue("@By", Environment.UserName ?? "");
                history.ExecuteNonQuery();
            }
        }

        // A new Completed row for the invoiced part of an item.
        private static void InsertCompletedRow(SQLiteConnection conn, SQLiteTransaction tx, long poId, long rowNo, string[] cells,
                                               string label, double? ordered, double take, long invoiceId, long fromItemId)
        {
            using (var add = new SQLiteCommand(@"
INSERT INTO PurchaseOrderItem (PoId, RowNo, Cells, ItemLabel, OrderedQty, QtyCompleted, Status, UpdatedOn, InvoiceId, SplitFromId)
VALUES (@Po, @Row, @Cells, @Label, @Ordered, @Qty, 'Invoice Generated', @Now, @Inv, @From);", conn, tx))
            {
                add.Parameters.AddWithValue("@Po", poId);
                add.Parameters.AddWithValue("@Row", rowNo);
                add.Parameters.AddWithValue("@Cells", string.Join(PurchaseOrderRepository.Separator.ToString(), cells));
                add.Parameters.AddWithValue("@Label", label);
                add.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)take : DBNull.Value);
                add.Parameters.AddWithValue("@Qty", take);
                add.Parameters.AddWithValue("@Now", Now());
                add.Parameters.AddWithValue("@Inv", invoiceId);
                add.Parameters.AddWithValue("@From", fromItemId);
                add.ExecuteNonQuery();
            }
        }

        // ---- Change or delete an invoice ----------------------------------------------

        // The invoice with its lines and the purchase order items the lines take from, for changing it.
        // The quantity a line can have is what it took (more is added from the purchase orders as a new line).
        public Invoice GetInvoice(long id)
        {
            Invoice inv = null;
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand("SELECT * FROM Invoice WHERE Id = @Id;", conn))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    using (var r = cmd.ExecuteReader())
                    {
                        if (!r.Read()) return null;
                        DateTime d;
                        DateTime.TryParseExact(r.GetString(r.GetOrdinal("InvoiceDate")), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
                        inv = new Invoice
                        {
                            Id = id,
                            InvoiceNo = r.GetInt32(r.GetOrdinal("InvoiceNo")),
                            DcNo = r.GetInt32(r.GetOrdinal("DcNo")),
                            FinYear = r.GetString(r.GetOrdinal("FinYear")),
                            ClientCode = r.GetString(r.GetOrdinal("ClientCode")),
                            ClientName = r.GetString(r.GetOrdinal("ClientName")),
                            InvoiceDate = d,
                            OrderNos = r.GetString(r.GetOrdinal("OrderNos")),
                            PackingDetails = r.GetString(r.GetOrdinal("PackingDetails")),
                            TransporterName = r.GetString(r.GetOrdinal("TransporterName")),
                            LrNo = r.GetString(r.GetOrdinal("LrNo")),
                            VehicleNo = r.GetString(r.GetOrdinal("VehicleNo")),
                            PermitNo = r.GetString(r.GetOrdinal("PermitNo")),
                            IgstPercent = r.GetDouble(r.GetOrdinal("IgstPercent")),
                            CourierCharges = r.GetDouble(r.GetOrdinal("CourierCharges")),
                            RoundOff = r.GetDouble(r.GetOrdinal("RoundOff")),
                            Folder = AppPaths.InvoiceFull(r.GetString(r.GetOrdinal("Folder"))),
                            CreatedOn = r.GetString(r.GetOrdinal("CreatedOn"))
                        };
                    }
                }
                var byId = new Dictionary<long, InvoiceLine>();
                using (var cmd = new SQLiteCommand(
                    "SELECT Id, ItemCode, Description, Hsn, Qty, UnitPrice, Discount, CaseNo, OrderNos FROM InvoiceLine WHERE InvoiceId = @Id ORDER BY LineNo, Id;", conn))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    using (var r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            var line = new InvoiceLine
                            {
                                Id = r.GetInt64(0),
                                ItemCode = r.GetString(1),
                                Description = r.GetString(2),
                                Hsn = r.GetString(3),
                                Qty = r.GetDouble(4),
                                UnitPrice = r.GetDouble(5),
                                DiscountPercent = r.GetDouble(6),
                                CaseNo = r.GetString(7),
                                OrderNos = r.GetString(8)
                            };
                            byId[line.Id] = line;
                            inv.Lines.Add(line);
                        }
                    }
                }
                using (var cmd = new SQLiteCommand(@"
SELECT s.LineId, s.PoId, s.PoItemId, s.Qty, CASE WHEN p.PoNumber <> '' THEN p.PoNumber ELSE p.FileName END
FROM InvoiceLineSource s JOIN PurchaseOrder p ON p.Id = s.PoId WHERE s.InvoiceId = @Id ORDER BY s.Id;", conn))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    using (var r = cmd.ExecuteReader())
                    {
                        while (r.Read())
                        {
                            InvoiceLine line;
                            if (byId.TryGetValue(r.GetInt64(0), out line))
                            {
                                line.Sources.Add(new InvoiceSource { PoId = r.GetInt64(1), PoItemId = r.GetInt64(2), Qty = r.GetDouble(3), PoName = r.GetString(4) });
                                line.MaxQty += r.GetDouble(3);
                            }
                        }
                    }
                }
            }
            return inv;
        }

        // Saves the changed invoice (lines added, removed or changed). The purchase order items of the old lines go back to
        // what they were before (Dispatched, ready to be invoiced), then the new lines take their items again, so the
        // purchase orders always show what the invoice now has. The number, the DC number, the client and the year stay.
        // Returns the purchase orders that are completed now (all items paid).
        public List<long> Update(Invoice inv)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                var touched = new HashSet<long>();
                ReverseInvoice(conn, tx, inv.Id, touched);
                using (var cmd = new SQLiteCommand(@"
UPDATE Invoice SET InvoiceDate = @Date, OrderNos = @Orders, PackingDetails = @Packing, TransporterName = @Transporter, LrNo = @Lr,
       VehicleNo = @Vehicle, PermitNo = @Permit, IgstPercent = @Igst, CourierCharges = @Courier, RoundOff = @Round,
       Subtotal = @Subtotal, Tax = @Tax, Total = @Total, Folder = @Folder WHERE Id = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Date", inv.InvoiceDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("@Orders", inv.OrderNos ?? "");
                    cmd.Parameters.AddWithValue("@Packing", inv.PackingDetails ?? "");
                    cmd.Parameters.AddWithValue("@Transporter", inv.TransporterName ?? "");
                    cmd.Parameters.AddWithValue("@Lr", inv.LrNo ?? "");
                    cmd.Parameters.AddWithValue("@Vehicle", inv.VehicleNo ?? "");
                    cmd.Parameters.AddWithValue("@Permit", inv.PermitNo ?? "");
                    cmd.Parameters.AddWithValue("@Igst", inv.IgstPercent);
                    cmd.Parameters.AddWithValue("@Courier", inv.CourierCharges);
                    cmd.Parameters.AddWithValue("@Round", inv.RoundOff);
                    cmd.Parameters.AddWithValue("@Subtotal", inv.Subtotal);
                    cmd.Parameters.AddWithValue("@Tax", inv.Tax);
                    cmd.Parameters.AddWithValue("@Total", inv.Total);
                    cmd.Parameters.AddWithValue("@Folder", AppPaths.InvoiceStored(inv.Folder));
                    cmd.Parameters.AddWithValue("@Id", inv.Id);
                    cmd.ExecuteNonQuery();
                }
                InsertLines(conn, tx, inv, inv.Id, touched);
                var finished = Recompute(conn, tx, inv.Id);
                tx.Commit();
                return finished;
            }
        }

        // Removes the invoice; its items go back to Dispatched in the purchase orders. An invoice with payments is not removed
        // (the payments are also in the expense tracker): delete the payments first.
        public void DeleteInvoice(long id)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM InvoicePayment WHERE InvoiceId = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    if (Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0)
                    {
                        throw new InvalidOperationException("Payments are recorded for this invoice. Delete the payments first (Payment received...).");
                    }
                }
                ReverseInvoice(conn, tx, id, new HashSet<long>());
                Exec(conn, tx, "DELETE FROM InvoicePo WHERE InvoiceId = " + id.ToString(CultureInfo.InvariantCulture) + ";");
                Exec(conn, tx, "DELETE FROM Invoice WHERE Id = " + id.ToString(CultureInfo.InvariantCulture) + ";");
                tx.Commit();
            }
        }

        // Gives the quantities the invoice took back to the purchase order items and removes its lines.
        private static void ReverseInvoice(SQLiteConnection conn, SQLiteTransaction tx, long invoiceId, HashSet<long> touchedPos)
        {
            var taken = new List<long[]>();
            var quantities = new List<double>();
            using (var cmd = new SQLiteCommand("SELECT PoId, PoItemId, SUM(Qty) FROM InvoiceLineSource WHERE InvoiceId = @Inv GROUP BY PoId, PoItemId;", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        taken.Add(new[] { r.GetInt64(0), r.GetInt64(1) });
                        quantities.Add(r.GetDouble(2));
                    }
                }
            }
            for (int i = 0; i < taken.Count; i++)
            {
                ReturnToItem(conn, tx, invoiceId, taken[i][0], taken[i][1], quantities[i]);
                touchedPos.Add(taken[i][0]);
            }
            Exec(conn, tx, "DELETE FROM InvoiceLineSource WHERE InvoiceId = " + invoiceId.ToString(CultureInfo.InvariantCulture) + ";");
            Exec(conn, tx, "DELETE FROM InvoiceLine WHERE InvoiceId = " + invoiceId.ToString(CultureInfo.InvariantCulture) + ";");
        }

        // What InvoiceItem did, undone for one item: q of it goes back to the original row as Dispatched.
        private static void ReturnToItem(SQLiteConnection conn, SQLiteTransaction tx, long invoiceId, long poId, long itemId, double q)
        {
            long rowNo;
            string status, cells, label, columns;
            double itemQty;
            double? ordered;
            using (var cmd = new SQLiteCommand(@"
SELECT i.RowNo, i.Status, i.Cells, i.ItemLabel, i.OrderedQty, i.QtyCompleted, p.Columns
FROM PurchaseOrderItem i JOIN PurchaseOrder p ON p.Id = i.PoId WHERE i.Id = @Id;", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Id", itemId);
                using (var r = cmd.ExecuteReader())
                {
                    if (!r.Read())
                    {
                        return;     // the item was deleted from the purchase order: nothing to give back
                    }
                    rowNo = r.GetInt64(0);
                    status = r.GetString(1);
                    cells = r.GetString(2);
                    label = r.GetString(3);
                    ordered = r.IsDBNull(4) ? (double?)null : r.GetDouble(4);
                    itemQty = r.GetDouble(5);
                    columns = r.GetString(6);
                }
            }
            int qtyCol = PoFields.QtyColumn(columns.Split(PurchaseOrderRepository.Separator));

            // another invoice that still has part of this item (the row split off for it keeps pointing to it)
            object otherInvoice = DBNull.Value;
            using (var cmd = new SQLiteCommand("SELECT MAX(InvoiceId) FROM InvoiceLineSource WHERE PoItemId = @Item AND InvoiceId <> @Inv;", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Item", itemId);
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                var v = cmd.ExecuteScalar();
                if (v != null && v != DBNull.Value) otherInvoice = v;
            }

            long doneId = 0;
            double doneOrdered = 0, doneQty = 0;
            string doneCells = null;
            using (var cmd = new SQLiteCommand(@"
SELECT Id, Cells, COALESCE(OrderedQty, 0), QtyCompleted FROM PurchaseOrderItem
WHERE PoId = @Po AND SplitFromId = @Src AND Status IN ('Invoice Generated', 'Completed') ORDER BY Id LIMIT 1;", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Po", poId);
                cmd.Parameters.AddWithValue("@Src", itemId);
                using (var r = cmd.ExecuteReader())
                {
                    if (r.Read())
                    {
                        doneId = r.GetInt64(0);
                        doneCells = r.GetString(1);
                        doneOrdered = r.GetDouble(2);
                        doneQty = r.GetDouble(3);
                    }
                }
            }

            if (doneId > 0)
            {
                // the invoiced part was a row of its own: it gets smaller (or goes), the original row gets the quantity back
                double left = doneQty - q;
                if (left <= 1e-9)
                {
                    Exec(conn, tx, "DELETE FROM PurchaseOrderItem WHERE Id = " + doneId.ToString(CultureInfo.InvariantCulture) + ";");
                }
                else
                {
                    using (var cmd = new SQLiteCommand(
                        "UPDATE PurchaseOrderItem SET Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, InvoiceId = @Inv, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Cells", WithQty(doneCells, qtyCol, left));
                        cmd.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)Math.Max(0, doneOrdered - q) : DBNull.Value);
                        cmd.Parameters.AddWithValue("@Qty", left);
                        cmd.Parameters.AddWithValue("@Inv", otherInvoice);
                        cmd.Parameters.AddWithValue("@Now", Now());
                        cmd.Parameters.AddWithValue("@Id", doneId);
                        cmd.ExecuteNonQuery();
                    }
                }
                double newOrdered = (ordered ?? 0) + q;
                using (var cmd = new SQLiteCommand(
                    "UPDATE PurchaseOrderItem SET Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, Status = 'Dispatched', UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Cells", WithQty(cells, qtyCol, newOrdered));
                    cmd.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)newOrdered : DBNull.Value);
                    cmd.Parameters.AddWithValue("@Qty", itemQty + q);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    cmd.Parameters.AddWithValue("@Id", itemId);
                    cmd.ExecuteNonQuery();
                }
                AddHistory(conn, tx, poId, itemId, label + " (" + PoFields.FormatQty(q) + " back from invoice)", itemQty, itemQty + q, "Dispatched");
            }
            else if (status == "Invoice Generated" || status == "Completed")
            {
                // the whole item was invoiced: the row itself is the invoiced row
                double remaining = itemQty - q;
                if (remaining > 1e-9)
                {
                    // other invoices still have part of it: that part becomes a row of its own, the rest goes back to Dispatched
                    Exec(conn, tx, "UPDATE PurchaseOrderItem SET RowNo = RowNo + 1 WHERE PoId = " + poId.ToString(CultureInfo.InvariantCulture) +
                                   " AND RowNo > " + rowNo.ToString(CultureInfo.InvariantCulture) + ";");
                    InsertCompletedRow(conn, tx, poId, rowNo + 1, WithQtyArray(cells, qtyCol, remaining), label, ordered, remaining, 0, itemId);
                    using (var cmd = new SQLiteCommand(
                        "UPDATE PurchaseOrderItem SET Status = @Status, InvoiceId = @Inv WHERE Id = last_insert_rowid();", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Status", status);
                        cmd.Parameters.AddWithValue("@Inv", otherInvoice);
                        cmd.ExecuteNonQuery();
                    }
                    using (var cmd = new SQLiteCommand(
                        "UPDATE PurchaseOrderItem SET Cells = @Cells, OrderedQty = @Ordered, QtyCompleted = @Qty, Status = 'Dispatched', InvoiceId = NULL, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Cells", WithQty(cells, qtyCol, q));
                        cmd.Parameters.AddWithValue("@Ordered", ordered.HasValue ? (object)q : DBNull.Value);
                        cmd.Parameters.AddWithValue("@Qty", q);
                        cmd.Parameters.AddWithValue("@Now", Now());
                        cmd.Parameters.AddWithValue("@Id", itemId);
                        cmd.ExecuteNonQuery();
                    }
                }
                else
                {
                    using (var cmd = new SQLiteCommand(
                        "UPDATE PurchaseOrderItem SET Status = 'Dispatched', InvoiceId = NULL, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Now", Now());
                        cmd.Parameters.AddWithValue("@Id", itemId);
                        cmd.ExecuteNonQuery();
                    }
                }
                AddHistory(conn, tx, poId, itemId, label + " (back from invoice)", itemQty, q, "Dispatched");
            }
        }

        private static string[] WithQtyArray(string cells, int qtyCol, double qty)
        {
            var arr = cells.Split(PurchaseOrderRepository.Separator);
            if (qtyCol >= 0 && qtyCol < arr.Length)
            {
                arr[qtyCol] = PoFields.FormatQty(qty);
            }
            return arr;
        }

        private static string WithQty(string cells, int qtyCol, double qty)
        {
            return string.Join(PurchaseOrderRepository.Separator.ToString(), WithQtyArray(cells, qtyCol, qty));
        }

        private static void AddHistory(SQLiteConnection conn, SQLiteTransaction tx, long poId, long itemId, string label, double oldQty, double newQty, string status)
        {
            using (var history = new SQLiteCommand(@"
INSERT INTO PurchaseOrderQtyHistory (PoId, ItemId, ItemLabel, OldQty, NewQty, StatusAfter, ChangedOn, ChangedBy)
VALUES (@Po, @Item, @Label, @Old, @New, @StatusAfter, @Now, @By);", conn, tx))
            {
                history.Parameters.AddWithValue("@Po", poId);
                history.Parameters.AddWithValue("@Item", itemId);
                history.Parameters.AddWithValue("@Label", label);
                history.Parameters.AddWithValue("@Old", oldQty);
                history.Parameters.AddWithValue("@New", newQty);
                history.Parameters.AddWithValue("@StatusAfter", status);
                history.Parameters.AddWithValue("@Now", Now());
                history.Parameters.AddWithValue("@By", Environment.UserName ?? "");
                history.ExecuteNonQuery();
            }
        }

        // ---- Old invoices (recorded only) ---------------------------------------------

        // Every purchase order of the client (open and completed), newest first.
        public List<PoChoice> GetPurchaseOrdersOfClient(string clientCode)
        {
            var list = new List<PoChoice>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT Id, CASE WHEN PoNumber <> '' THEN PoNumber ELSE FileName END, Status FROM PurchaseOrder WHERE ClientCode = @C ORDER BY Id DESC;", conn))
            {
                cmd.Parameters.AddWithValue("@C", clientCode ?? "");
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        list.Add(new PoChoice { Id = r.GetInt64(0), Name = r.GetString(1) + (r.GetString(2) == "Completed" ? "  (completed)" : "") });
                    }
                }
            }
            return list;
        }

        // An invoice that was made earlier, outside the application: only its number, client, purchase orders, date and total
        // are kept, so that it is listed, shown with its purchase orders and can get payments. The DC number is the invoice number.
        public long CreateRecord(int number, string clientCode, string clientName, DateTime date, double total, IEnumerable<long> poIds, string folder)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long id;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO Invoice (InvoiceNo, DcNo, FinYear, ClientCode, ClientName, InvoiceDate, OrderNos, IgstPercent, Subtotal, Tax, Total, Folder, CreatedOn, IsRecord)
VALUES (@No, @No, @Year, @ClientCode, @ClientName, @Date, @Orders, 0, @Total, 0, @Total, @Folder, @Now, 1);
SELECT last_insert_rowid();", conn, tx))
                {
                    var names = new List<string>();
                    foreach (var poId in poIds)
                    {
                        using (var n = new SQLiteCommand("SELECT CASE WHEN PoNumber <> '' THEN PoNumber ELSE FileName END FROM PurchaseOrder WHERE Id = @Id;", conn, tx))
                        {
                            n.Parameters.AddWithValue("@Id", poId);
                            var v = n.ExecuteScalar();
                            if (v != null) names.Add(Convert.ToString(v, CultureInfo.InvariantCulture));
                        }
                    }
                    cmd.Parameters.AddWithValue("@No", number);
                    cmd.Parameters.AddWithValue("@Year", FinancialYear.Of(date));
                    cmd.Parameters.AddWithValue("@ClientCode", clientCode ?? "");
                    cmd.Parameters.AddWithValue("@ClientName", clientName ?? "");
                    cmd.Parameters.AddWithValue("@Date", date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("@Orders", PoNumberText.Combine(names));
                    cmd.Parameters.AddWithValue("@Total", total);
                    cmd.Parameters.AddWithValue("@Folder", AppPaths.InvoiceStored(folder));
                    cmd.Parameters.AddWithValue("@Now", Now());
                    id = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                foreach (var poId in poIds)
                {
                    using (var link = new SQLiteCommand("INSERT OR IGNORE INTO InvoicePo (InvoiceId, PoId) VALUES (@Inv, @Po);", conn, tx))
                    {
                        link.Parameters.AddWithValue("@Inv", id);
                        link.Parameters.AddWithValue("@Po", poId);
                        link.ExecuteNonQuery();
                    }
                }
                tx.Commit();
                return id;
            }
        }

        // ---- Payments --------------------------------------------------------------------

        public List<InvoicePayment> GetPayments(long invoiceId)
        {
            var list = new List<InvoicePayment>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT Id, InvoiceId, PayDate, Amount, PayMode, RefId, Note, ExpenseId FROM InvoicePayment WHERE InvoiceId = @Inv ORDER BY PayDate, Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        DateTime d;
                        DateTime.TryParseExact(r.GetString(2), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
                        list.Add(new InvoicePayment
                        {
                            Id = r.GetInt64(0),
                            InvoiceId = r.GetInt64(1),
                            PayDate = d,
                            Amount = r.GetDouble(3),
                            PayMode = r.GetString(4),
                            RefId = r.GetString(5),
                            Note = r.GetString(6),
                            ExpenseId = r.GetInt64(7)
                        });
                    }
                }
            }
            return list;
        }

        // Saves a payment and adds it to the expense tracker as income. Items of the purchase orders become Completed when the
        // payments of every invoice they are in reach the invoice totals. Returns the purchase orders that are now fully completed.
        public List<long> AddPayment(InvoicePayment p, InvoiceListRow inv)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long expenseId;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO Expense (EntryDate, BillNo, PartyName, Description, PayMode, RefId, IsIncome, Amount, CreatedOn)
VALUES (@Date, @Bill, @Party, @Desc, @Mode, @Ref, 1, @Amount, @Now);
SELECT last_insert_rowid();", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Date", p.PayDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("@Bill", inv.InvoiceRefText);
                    cmd.Parameters.AddWithValue("@Party", inv.ClientName ?? "");
                    cmd.Parameters.AddWithValue("@Desc", ("Payment received for invoice " + inv.InvoiceRefText + (string.IsNullOrWhiteSpace(p.Note) ? "" : " - " + p.Note.Trim())));
                    cmd.Parameters.AddWithValue("@Mode", p.PayMode);
                    cmd.Parameters.AddWithValue("@Ref", (p.RefId ?? "").Trim());
                    cmd.Parameters.AddWithValue("@Amount", p.Amount);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    expenseId = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                using (var cmd = new SQLiteCommand(@"
INSERT INTO InvoicePayment (InvoiceId, PayDate, Amount, PayMode, RefId, Note, ExpenseId, CreatedOn)
VALUES (@Inv, @Date, @Amount, @Mode, @Ref, @Note, @Exp, @Now);", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Inv", p.InvoiceId);
                    cmd.Parameters.AddWithValue("@Date", p.PayDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("@Amount", p.Amount);
                    cmd.Parameters.AddWithValue("@Mode", p.PayMode);
                    cmd.Parameters.AddWithValue("@Ref", (p.RefId ?? "").Trim());
                    cmd.Parameters.AddWithValue("@Note", (p.Note ?? "").Trim());
                    cmd.Parameters.AddWithValue("@Exp", expenseId);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    cmd.ExecuteNonQuery();
                }
                var finished = Recompute(conn, tx, p.InvoiceId);
                tx.Commit();
                return finished;
            }
        }

        // A payment entered by mistake: it and its expense tracker line are removed, and items go back to Invoice Generated
        // when their invoice is no longer fully paid.
        public void DeletePayment(long paymentId)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long invoiceId = 0, expenseId = 0;
                using (var cmd = new SQLiteCommand("SELECT InvoiceId, ExpenseId FROM InvoicePayment WHERE Id = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Id", paymentId);
                    using (var r = cmd.ExecuteReader())
                    {
                        if (!r.Read()) return;
                        invoiceId = r.GetInt64(0);
                        expenseId = r.GetInt64(1);
                    }
                }
                using (var cmd = new SQLiteCommand("DELETE FROM InvoicePayment WHERE Id = @Id;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Id", paymentId);
                    cmd.ExecuteNonQuery();
                }
                if (expenseId > 0)
                {
                    using (var cmd = new SQLiteCommand("DELETE FROM Expense WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Id", expenseId);
                        cmd.ExecuteNonQuery();
                    }
                }
                Recompute(conn, tx, invoiceId);
                tx.Commit();
            }
        }

        private const string UnpaidInvoiceOfItem = @"
EXISTS (SELECT 1 FROM InvoiceLineSource s JOIN Invoice v ON v.Id = s.InvoiceId
        WHERE s.PoItemId = COALESCE(PurchaseOrderItem.SplitFromId, PurchaseOrderItem.Id)
          AND COALESCE((SELECT SUM(Amount) FROM InvoicePayment WHERE InvoiceId = v.Id), 0) < v.Total - 0.005)";

        // Items of the invoice: Completed when every invoice they are in is fully paid, otherwise Invoice Generated.
        private static List<long> Recompute(SQLiteConnection conn, SQLiteTransaction tx, long invoiceId)
        {
            // the invoice lines point to the item the quantity was taken from; the invoiced part of a split item is a row split off it
            const string ofInvoice = "COALESCE(SplitFromId, Id) IN (SELECT PoItemId FROM InvoiceLineSource WHERE InvoiceId = @Inv)";
            using (var cmd = new SQLiteCommand(
                "UPDATE PurchaseOrderItem SET Status = 'Completed', UpdatedOn = @Now WHERE Status = 'Invoice Generated' AND " + ofInvoice +
                " AND NOT " + UnpaidInvoiceOfItem + ";", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                cmd.Parameters.AddWithValue("@Now", Now());
                cmd.ExecuteNonQuery();
            }
            using (var cmd = new SQLiteCommand(
                "UPDATE PurchaseOrderItem SET Status = 'Invoice Generated', UpdatedOn = @Now WHERE Status = 'Completed' AND " + ofInvoice +
                " AND " + UnpaidInvoiceOfItem + ";", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                cmd.Parameters.AddWithValue("@Now", Now());
                cmd.ExecuteNonQuery();
            }

            // purchase orders of the invoice whose items are all Completed now
            var finished = new List<long>();
            using (var cmd = new SQLiteCommand(@"
SELECT p.Id FROM PurchaseOrder p
WHERE p.Status = 'Open' AND p.Id IN (SELECT PoId FROM InvoiceLineSource WHERE InvoiceId = @Inv)
  AND NOT EXISTS (SELECT 1 FROM PurchaseOrderItem i WHERE i.PoId = p.Id AND i.Status <> 'Completed')
  AND EXISTS (SELECT 1 FROM PurchaseOrderItem i WHERE i.PoId = p.Id);", conn, tx))
            {
                cmd.Parameters.AddWithValue("@Inv", invoiceId);
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read()) finished.Add(r.GetInt64(0));
                }
            }
            return finished;
        }

        // ---- Read ----------------------------------------------------------------

        public List<InvoiceListRow> GetInvoices()
        {
            return Query("SELECT * FROM Invoice ORDER BY FinYear DESC, InvoiceNo DESC;", null);
        }

        public InvoiceListRow GetInvoiceRow(long id)
        {
            return Query("SELECT * FROM Invoice WHERE Id = " + id.ToString(CultureInfo.InvariantCulture) + ";", null).FirstOrDefault();
        }

        // The invoice with this number, or null.
        public InvoiceListRow FindByNumber(int number, string finYear)
        {
            return Query("SELECT * FROM Invoice WHERE InvoiceNo = " + number.ToString(CultureInfo.InvariantCulture) +
                         " AND FinYear = '" + (finYear ?? "").Replace("'", "''") + "';", null).FirstOrDefault();
        }

        // Every invoice that has items of the purchase order.
        public List<InvoiceListRow> GetInvoicesForPo(long poId)
        {
            return Query(@"SELECT * FROM Invoice WHERE Id IN (SELECT InvoiceId FROM InvoiceLineSource WHERE PoId = @Po
                                                  UNION SELECT InvoiceId FROM InvoicePo WHERE PoId = @Po)
ORDER BY FinYear DESC, InvoiceNo DESC;", poId);
        }

        private static List<InvoiceListRow> Query(string sql, long? poId)
        {
            var result = new List<InvoiceListRow>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                if (poId.HasValue)
                {
                    cmd.Parameters.AddWithValue("@Po", poId.Value);
                }
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        result.Add(new InvoiceListRow
                        {
                            Id = r.GetInt64(r.GetOrdinal("Id")),
                            InvoiceNoText = r.GetInt32(r.GetOrdinal("InvoiceNo")).ToString("D3", CultureInfo.InvariantCulture),
                            DcNoText = r.GetInt32(r.GetOrdinal("DcNo")).ToString("D3", CultureInfo.InvariantCulture),
                            FinYear = r.GetString(r.GetOrdinal("FinYear")),
                            ClientName = r.GetString(r.GetOrdinal("ClientName")),
                            InvoiceDate = r.GetString(r.GetOrdinal("InvoiceDate")),
                            OrderNos = r.GetString(r.GetOrdinal("OrderNos")),
                            Total = r.GetDouble(r.GetOrdinal("Total")),
                            Folder = AppPaths.InvoiceFull(r.GetString(r.GetOrdinal("Folder"))),
                            IsRecord = r.GetInt32(r.GetOrdinal("IsRecord")) != 0
                        });
                    }
                }
            }
            // what has been received for each invoice
            var paid = new Dictionary<long, double>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT InvoiceId, SUM(Amount) FROM InvoicePayment GROUP BY InvoiceId;", conn))
            using (var r = cmd.ExecuteReader())
            {
                while (r.Read()) paid[r.GetInt64(0)] = r.GetDouble(1);
            }
            foreach (var row in result)
            {
                double p;
                if (paid.TryGetValue(row.Id, out p)) row.Paid = Math.Round(p, 2);
            }
            return result;
        }

        // ---- Helpers ---------------------------------------------------------------

        private static SQLiteConnection Open()
        {
            var conn = new SQLiteConnection(ConnectionString);
            conn.Open();
            return conn;
        }

        private static string Now()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }
    }
}