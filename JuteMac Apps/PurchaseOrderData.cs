using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace JuteMac_Apps
{
    // Status of one item of a purchase order.
    public static class PoStatus
    {
        public const string NotYetStarted = "Not Yet Started";
        public const string InProgress = "In Progress";
        public const string Completed = "Completed";
        public const string Dispatched = "Dispatched";

        // Set when an invoice is made for the item; it becomes Completed when the payment of the invoice(s) is received.
        // It is not chosen by hand, so it is not in All (the list of the statuses that can be set).
        public const string InvoiceGenerated = "Invoice Generated";

        public static readonly string[] All = { NotYetStarted, InProgress, Dispatched, Completed };

        // every status an item can show
        public static readonly string[] AllShown = { NotYetStarted, InProgress, Dispatched, InvoiceGenerated, Completed };

        // Order of the work: Not Yet Started, In Progress, Dispatched, Invoice Generated, Completed. Only Completed items are finished;
        // a Dispatched item waits for its invoice, and an Invoice Generated item for the payment.
        public static bool IsFinished(string status)
        {
            return status == Completed;
        }

        // Status of a whole purchase order (kept in the PurchaseOrder table)
        public const string Open = "Open";
        public const string Done = "Completed";
    }

    // One purchase order PDF received from a client.
    public class PurchaseOrder
    {
        public long Id { get; set; }
        public string ClientCode { get; set; }       // CL001 ...
        public string ClientName { get; set; }
        public string FileName { get; set; }
        public string FilePath { get; set; }
        public string[] Columns { get; set; }        // the column headings found in the PDF table
        public string Status { get; set; }           // Open or Completed
        public string ReceivedOn { get; set; }
        public string CompletedOn { get; set; }
        public string PoNumber { get; set; }         // the purchase order number printed in the PDF (can be edited)
        public string PoDate { get; set; }           // the date of the purchase order (yyyy-MM-dd), typed by hand; empty when not known
        public const string ManualPrefix = "manual:";
        // a purchase order typed in by hand has no PDF file; its "path" is only a unique name
        public bool IsManual { get { return (FilePath ?? "").StartsWith(ManualPrefix, StringComparison.Ordinal); } }

        public PurchaseOrder()
        {
            ClientCode = "";
            ClientName = "";
            FileName = "";
            FilePath = "";
            Columns = new string[0];
            Status = PoStatus.Open;
            ReceivedOn = "";
            CompletedOn = "";
            PoNumber = "";
            PoDate = "";
        }

        public bool IsCompleted
        {
            get { return Status == PoStatus.Done; }
        }
    }

    // One row of the table in the PDF, with the progress entered for it.
    public class PoItem
    {
        public long Id { get; set; }
        public long PoId { get; set; }
        public int RowNo { get; set; }
        public string[] Cells { get; set; }          // the text of every column of the PDF row
        public string ItemLabel { get; set; }        // short name for the dashboard and the history (code and description)
        public double? OrderedQty { get; set; }      // null when the PDF has no quantity column
        public double QtyCompleted { get; set; }
        public string Status { get; set; }

        public PoItem()
        {
            Cells = new string[0];
            ItemLabel = "";
            Status = PoStatus.NotYetStarted;
        }

        public double? Pending
        {
            get
            {
                if (!OrderedQty.HasValue)
                {
                    return null;
                }
                return Math.Max(0, OrderedQty.Value - QtyCompleted);
            }
        }
    }

    // A new quantity / status for an item, to be saved.
    public class PoItemChange
    {
        public long ItemId { get; set; }
        public double NewQty { get; set; }
        public string NewStatus { get; set; }

        // set only when the text of the row was edited by hand
        public string[] NewCells { get; set; }
        public string NewLabel { get; set; }
        public double? NewOrderedQty { get; set; }
    }

    public class PoHistoryEntry
    {
        public string ChangedOn { get; set; }
        public string ItemLabel { get; set; }
        public double OldQty { get; set; }
        public double NewQty { get; set; }
        public string StatusAfter { get; set; }
        public string ChangedBy { get; set; }
    }

    // Rows for the dashboard
    public class PoClientSummary
    {
        public string ClientCode { get; set; }
        public string ClientName { get; set; }
        public int Total { get; set; }
        public int Open { get; set; }
        public int Completed { get; set; }
    }

    public class PoOpenOrderRow
    {
        public long PoId { get; set; }
        public string ClientName { get; set; }
        public string FileName { get; set; }
        public string FilePath { get; set; }
        public string ReceivedOn { get; set; }
        public int ItemCount { get; set; }
        public int CompletedCount { get; set; }
    }

    // One item of a purchase order for the dashboard. The rows an item was split into when it was invoiced in parts are added up,
    // so the dashboard shows the item once, as it was ordered.
    public class PoDashItem
    {
        public long PoId { get; set; }
        public string ClientName { get; set; }
        public string FileName { get; set; }
        public string FilePath { get; set; }
        public string ReceivedOn { get; set; }
        public int RowNo { get; set; }
        public string ItemLabel { get; set; }
        public string SearchText { get; set; }      // every cell of the row (item code, description ...) for the search box
        public double? Ordered { get; set; }
        public double Completed { get; set; }       // paid for (status Completed)
        public double Invoiced { get; set; }        // invoice made, payment not received (Invoice Generated)
        public double Dispatched { get; set; }      // dispatched, not invoiced yet
        public List<string> Statuses { get; set; }  // the statuses of its rows, in the order of the work
        public bool HasOpen { get { return Statuses.Contains(PoStatus.NotYetStarted) || Statuses.Contains(PoStatus.InProgress); } }
        public bool HasDispatched { get { return Statuses.Contains(PoStatus.Dispatched); } }
        public bool HasInvoiced { get { return Statuses.Contains(PoStatus.InvoiceGenerated); } }
        public bool IsDone { get { return Statuses.Count > 0 && Statuses.All(s => s == PoStatus.Completed); } }

        public double? Pending
        {
            get { return Ordered.HasValue ? (double?)Math.Max(0, Ordered.Value - Completed - Invoiced - Dispatched) : null; }
        }
    }

    public class PoPendingItemRow
    {
        public long PoId { get; set; }
        public string ClientName { get; set; }
        public string FileName { get; set; }
        public string ItemLabel { get; set; }
        public double? OrderedQty { get; set; }
        public double QtyCompleted { get; set; }
        public string Status { get; set; }
    }

    // How a change of quantity or status affects the item (no user interface, no database).
    public static class PoRules
    {
        private const double Tolerance = 1e-9;

        // The quantity completed was edited: the status follows it.
        public static PoItemChange ForQuantity(PoItem item, double newQty)
        {
            if (item.Status == PoStatus.InvoiceGenerated)
            {
                // an invoice was made for it: only the payment changes it
                return new PoItemChange { ItemId = item.Id, NewQty = item.QtyCompleted, NewStatus = item.Status };
            }
            string status;
            if (item.OrderedQty.HasValue && item.OrderedQty.Value > 0 && newQty >= item.OrderedQty.Value - Tolerance)
            {
                // the whole quantity is done: an item that was already Dispatched stays Dispatched
                status = item.Status == PoStatus.Dispatched ? PoStatus.Dispatched : PoStatus.Completed;
            }
            else if (newQty > 0)
            {
                // a part of a Dispatched item can be dispatched: it stays Dispatched
                status = item.Status == PoStatus.Dispatched ? PoStatus.Dispatched : PoStatus.InProgress;
            }
            else
            {
                status = PoStatus.NotYetStarted;
            }
            return new PoItemChange { ItemId = item.Id, NewQty = newQty, NewStatus = status };
        }

        // The status was chosen: marking an item Completed or Dispatched also fills its whole ordered quantity.
        public static PoItemChange ForStatus(PoItem item, string newStatus)
        {
            if (item.Status == PoStatus.InvoiceGenerated || newStatus == PoStatus.InvoiceGenerated)
            {
                return new PoItemChange { ItemId = item.Id, NewQty = item.QtyCompleted, NewStatus = item.Status };
            }
            double qty = item.QtyCompleted;
            bool fill = newStatus == PoStatus.Completed ||
                        (newStatus == PoStatus.Dispatched && qty <= 0);   // a quantity typed before (3 of 6) is kept for Dispatched
            if (fill && item.OrderedQty.HasValue && item.OrderedQty.Value > 0)
            {
                qty = item.OrderedQty.Value;
            }
            return new PoItemChange { ItemId = item.Id, NewQty = qty, NewStatus = newStatus };
        }

        // Reads a number such as "1,250.50" or "10 Nos" from the text of a cell. Returns null when there is none.
        public static double? ParseQuantity(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }
            var match = Regex.Match(text, @"\d[\d,]*(\.\d+)?");
            if (!match.Success)
            {
                return null;
            }
            double value;
            if (double.TryParse(match.Value.Replace(",", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            {
                return value;
            }
            return null;
        }
    }

    // All database access for purchase orders. They are kept in the application's one database file (SpareList.db),
    // in their own tables; every row says which client it belongs to. Every query is parameterised.
    public class PurchaseOrderRepository
    {
        public const char Separator = '\u001F';       // between the cells of a row (cannot occur in text read from a PDF)

        private const string CreateTablesSql = @"
CREATE TABLE IF NOT EXISTS PurchaseOrder (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    ClientCode  TEXT NOT NULL DEFAULT '',
    ClientName  TEXT NOT NULL,
    FileName    TEXT NOT NULL,
    FilePath    TEXT NOT NULL,
    Columns     TEXT NOT NULL DEFAULT '',
    Status      TEXT NOT NULL DEFAULT 'Open',
    ReceivedOn  TEXT NOT NULL,
    CompletedOn TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS IX_PurchaseOrder_Client ON PurchaseOrder (ClientCode);
CREATE INDEX IF NOT EXISTS IX_PurchaseOrder_Path   ON PurchaseOrder (FilePath);

CREATE TABLE IF NOT EXISTS PurchaseOrderItem (
    Id           INTEGER PRIMARY KEY AUTOINCREMENT,
    PoId         INTEGER NOT NULL REFERENCES PurchaseOrder (Id) ON DELETE CASCADE,
    RowNo        INTEGER NOT NULL,
    Cells        TEXT NOT NULL DEFAULT '',
    ItemLabel    TEXT NOT NULL DEFAULT '',
    OrderedQty   REAL,
    QtyCompleted REAL NOT NULL DEFAULT 0,
    Status       TEXT NOT NULL DEFAULT 'Not Yet Started',
    UpdatedOn    TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS IX_PurchaseOrderItem_Po ON PurchaseOrderItem (PoId);

CREATE TABLE IF NOT EXISTS PurchaseOrderQtyHistory (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    PoId        INTEGER NOT NULL,
    ItemId      INTEGER NOT NULL,
    ItemLabel   TEXT NOT NULL DEFAULT '',
    OldQty      REAL NOT NULL,
    NewQty      REAL NOT NULL,
    StatusAfter TEXT NOT NULL DEFAULT '',
    ChangedOn   TEXT NOT NULL,
    ChangedBy   TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS IX_PurchaseOrderQtyHistory_Po ON PurchaseOrderQtyHistory (PoId);";

        private static string ConnectionString
        {
            get { return "Data Source=" + SpareListRepository.DbPath + ";Version=3;Foreign Keys=True;"; }
        }

        public void EnsureDatabase()
        {
            Directory.CreateDirectory(SpareListRepository.DbFolder);
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand(CreateTablesSql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
                // added later: the purchase order number of the PDF
                bool found;
                using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('PurchaseOrder') WHERE name = 'PoNumber';", conn))
                {
                    found = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
                }
                if (!found)
                {
                    using (var cmd = new SQLiteCommand("ALTER TABLE PurchaseOrder ADD COLUMN PoNumber TEXT NOT NULL DEFAULT '';", conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                }
                // added later: the date of the purchase order
                using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('PurchaseOrder') WHERE name = 'PoDate';", conn))
                {
                    if (Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) == 0)
                    {
                        using (var alter = new SQLiteCommand("ALTER TABLE PurchaseOrder ADD COLUMN PoDate TEXT NOT NULL DEFAULT '';", conn))
                        {
                            alter.ExecuteNonQuery();
                        }
                    }
                }
                // the file paths are kept relative to the Purchase Order folder (older rows hold the full path)
                var oldPaths = new List<KeyValuePair<long, string>>();
                using (var cmd = new SQLiteCommand("SELECT Id, FilePath FROM PurchaseOrder;", conn))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        string stored = reader.GetString(1);
                        string relative = AppPaths.PoStored(stored);
                        if (relative != stored) oldPaths.Add(new KeyValuePair<long, string>(reader.GetInt64(0), relative));
                    }
                }
                foreach (var pair in oldPaths)
                {
                    using (var cmd = new SQLiteCommand("UPDATE PurchaseOrder SET FilePath = @P WHERE Id = @Id;", conn))
                    {
                        cmd.Parameters.AddWithValue("@P", pair.Value);
                        cmd.Parameters.AddWithValue("@Id", pair.Key);
                        cmd.ExecuteNonQuery();
                    }
                }
                // the rows made when an item is invoiced in parts (also added by the invoice part; the dashboard needs it)
                using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('PurchaseOrderItem') WHERE name = 'SplitFromId';", conn))
                {
                    if (Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) == 0)
                    {
                        using (var alter = new SQLiteCommand("ALTER TABLE PurchaseOrderItem ADD COLUMN SplitFromId INTEGER;", conn))
                        {
                            alter.ExecuteNonQuery();
                        }
                    }
                }
            }
        }

        // single spaces inside the cells (a PDF made from an Excel sheet leaves many spaces and line breaks)
        private static string[] TidyCells(string[] cells)
        {
            for (int i = 0; i < cells.Length; i++)
            {
                cells[i] = PoTableCleaner.Tidy(cells[i]);
            }
            return cells;
        }

        // The PDF was renamed after its purchase order number.
        public void UpdateFile(long poId, string filePath, string fileName)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("UPDATE PurchaseOrder SET FilePath = @Path, FileName = @Name WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Path", AppPaths.PoStored(filePath));
                cmd.Parameters.AddWithValue("@Name", fileName ?? "");
                cmd.Parameters.AddWithValue("@Id", poId);
                cmd.ExecuteNonQuery();
            }
        }

        public void UpdatePoNumber(long poId, string poNumber)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("UPDATE PurchaseOrder SET PoNumber = @No WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@No", (poNumber ?? "").Trim());
                cmd.Parameters.AddWithValue("@Id", poId);
                cmd.ExecuteNonQuery();
            }
        }

        // The date of the purchase order (yyyy-MM-dd); empty clears it.
        public void UpdatePoDate(long poId, string date)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("UPDATE PurchaseOrder SET PoDate = @D WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@D", date ?? "");
                cmd.Parameters.AddWithValue("@Id", poId);
                cmd.ExecuteNonQuery();
            }
        }

        // The financial year of every purchase order, by file path (upper case): from the PO date, and for an order
        // without a date from the day it was received.
        public Dictionary<string, string> GetFinYearByPath()
        {
            var result = new Dictionary<string, string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT FilePath, PoDate, ReceivedOn FROM PurchaseOrder;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result[AppPaths.PoFull(reader.GetString(0)).ToUpperInvariant()] = FinYearOf(reader.GetString(1), reader.GetString(2));
                }
            }
            return result;
        }

        public static string FinYearOf(string poDate, string receivedOn)
        {
            DateTime d;
            if (poDate != null && poDate.Length >= 10 && DateTime.TryParseExact(poDate.Substring(0, 10), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
            {
                return FinancialYear.Of(d);
            }
            if (receivedOn != null && receivedOn.Length >= 10 && DateTime.TryParseExact(receivedOn.Substring(0, 10), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
            {
                return FinancialYear.Of(d);
            }
            return "";
        }

        // The purchase orders that were typed in by hand (they have no file in the folders).
        public List<PurchaseOrder> GetManualOrders()
        {
            var list = new List<PurchaseOrder>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT * FROM PurchaseOrder WHERE FilePath LIKE 'manual:%';", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read()) list.Add(ReadOrder(reader));
            }
            return list;
        }

        // A new empty row at the end of a purchase order.
        public PoItem AddItem(long poId, int columnCount)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                int rowNo;
                using (var cmd = new SQLiteCommand("SELECT COALESCE(MAX(RowNo), 0) + 1 FROM PurchaseOrderItem WHERE PoId = @Po;", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Po", poId);
                    rowNo = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                var cells = new string[columnCount];
                for (int i = 0; i < cells.Length; i++) cells[i] = "";
                long id;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO PurchaseOrderItem (PoId, RowNo, Cells, ItemLabel, OrderedQty, QtyCompleted, Status, UpdatedOn)
VALUES (@Po, @RowNo, @Cells, @Label, NULL, 0, 'Not Yet Started', @Now);
SELECT last_insert_rowid();", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Po", poId);
                    cmd.Parameters.AddWithValue("@RowNo", rowNo);
                    cmd.Parameters.AddWithValue("@Cells", string.Join(Separator.ToString(), cells));
                    cmd.Parameters.AddWithValue("@Label", "Row " + rowNo);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    id = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                tx.Commit();
                return new PoItem { Id = id, PoId = poId, RowNo = rowNo, Cells = cells, ItemLabel = "Row " + rowNo, Status = PoStatus.NotYetStarted };
            }
        }

        // Deletes rows of a purchase order. A row that is in an invoice (or was split by an invoice) cannot be deleted:
        // the invoice has to be changed or deleted first. Returns a message when some row was refused (those are kept).
        public string DeleteItems(IEnumerable<long> itemIds)
        {
            var refused = new List<string>();
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                bool invoices;
                using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM sqlite_master WHERE type = 'table' AND name = 'InvoiceLineSource';", conn, tx))
                {
                    invoices = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
                }
                foreach (long id in itemIds)
                {
                    string label = "";
                    string status = "";
                    long? split = null;
                    using (var cmd = new SQLiteCommand("SELECT ItemLabel, Status, SplitFromId FROM PurchaseOrderItem WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        using (var r = cmd.ExecuteReader())
                        {
                            if (!r.Read()) continue;
                            label = r.GetString(0);
                            status = r.GetString(1);
                            if (!r.IsDBNull(2)) split = r.GetInt64(2);
                        }
                    }
                    bool inUse = split.HasValue || status == PoStatus.InvoiceGenerated;
                    if (!inUse)
                    {
                        using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM PurchaseOrderItem WHERE SplitFromId = @Id;", conn, tx))
                        {
                            cmd.Parameters.AddWithValue("@Id", id);
                            inUse = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
                        }
                    }
                    if (!inUse && invoices)
                    {
                        using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM InvoiceLineSource WHERE PoItemId = @Id;", conn, tx))
                        {
                            cmd.Parameters.AddWithValue("@Id", id);
                            inUse = Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
                        }
                    }
                    if (inUse)
                    {
                        refused.Add(label);
                        continue;
                    }
                    using (var cmd = new SQLiteCommand("DELETE FROM PurchaseOrderItem WHERE Id = @Id;", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        cmd.ExecuteNonQuery();
                    }
                }
                tx.Commit();
            }
            return refused.Count == 0 ? null :
                "These rows are in an invoice and were not deleted (change or delete the invoice first):\n\n" + string.Join("\n", refused);
        }

        // ---- Create ----------------------------------------------------------

        // Saves a purchase order and all the rows of its table (every item starts as Not Yet Started).
        public long AddPurchaseOrder(PurchaseOrder po, List<PoItem> items)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long id;
                using (var cmd = new SQLiteCommand(@"
INSERT INTO PurchaseOrder (ClientCode, ClientName, FileName, FilePath, Columns, Status, ReceivedOn, CompletedOn, PoNumber, PoDate)
VALUES (@ClientCode, @ClientName, @FileName, @FilePath, @Columns, 'Open', @Now, '', @PoNumber, @PoDate);
SELECT last_insert_rowid();", conn, tx))
                {
                    cmd.Parameters.AddWithValue("@ClientCode", po.ClientCode ?? "");
                    cmd.Parameters.AddWithValue("@ClientName", po.ClientName ?? "");
                    cmd.Parameters.AddWithValue("@FileName", po.FileName ?? "");
                    cmd.Parameters.AddWithValue("@FilePath", AppPaths.PoStored(po.FilePath));
                    cmd.Parameters.AddWithValue("@PoNumber", (po.PoNumber ?? "").Trim());
                    cmd.Parameters.AddWithValue("@PoDate", po.PoDate ?? "");
                    cmd.Parameters.AddWithValue("@Columns", string.Join(Separator.ToString(), po.Columns));
                    cmd.Parameters.AddWithValue("@Now", Now());
                    id = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }

                foreach (var item in items)
                {
                    using (var cmd = new SQLiteCommand(@"
INSERT INTO PurchaseOrderItem (PoId, RowNo, Cells, ItemLabel, OrderedQty, QtyCompleted, Status, UpdatedOn)
VALUES (@PoId, @RowNo, @Cells, @ItemLabel, @OrderedQty, 0, 'Not Yet Started', @Now);", conn, tx))
                    {
                        cmd.Parameters.AddWithValue("@PoId", id);
                        cmd.Parameters.AddWithValue("@RowNo", item.RowNo);
                        cmd.Parameters.AddWithValue("@Cells", string.Join(Separator.ToString(), item.Cells));
                        cmd.Parameters.AddWithValue("@ItemLabel", item.ItemLabel ?? "");
                        cmd.Parameters.AddWithValue("@OrderedQty", item.OrderedQty.HasValue ? (object)item.OrderedQty.Value : DBNull.Value);
                        cmd.Parameters.AddWithValue("@Now", Now());
                        cmd.ExecuteNonQuery();
                    }
                }
                tx.Commit();
                return id;
            }
        }

        // ---- Read ------------------------------------------------------------

        public PurchaseOrder GetByPath(string path)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT * FROM PurchaseOrder WHERE FilePath = @Path COLLATE NOCASE;", conn))
            {
                cmd.Parameters.AddWithValue("@Path", AppPaths.PoStored(path));
                using (var reader = cmd.ExecuteReader())
                {
                    return reader.Read() ? ReadOrder(reader) : null;
                }
            }
        }

        public List<PoItem> GetItems(long poId)
        {
            var result = new List<PoItem>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT * FROM PurchaseOrderItem WHERE PoId = @PoId ORDER BY RowNo;", conn))
            {
                cmd.Parameters.AddWithValue("@PoId", poId);
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(new PoItem
                        {
                            Id = reader.GetInt64(reader.GetOrdinal("Id")),
                            PoId = reader.GetInt64(reader.GetOrdinal("PoId")),
                            RowNo = reader.GetInt32(reader.GetOrdinal("RowNo")),
                            Cells = TidyCells(SplitCells(reader.GetString(reader.GetOrdinal("Cells")))),
                            ItemLabel = reader.GetString(reader.GetOrdinal("ItemLabel")),
                            OrderedQty = reader.IsDBNull(reader.GetOrdinal("OrderedQty")) ? (double?)null : reader.GetDouble(reader.GetOrdinal("OrderedQty")),
                            QtyCompleted = reader.GetDouble(reader.GetOrdinal("QtyCompleted")),
                            Status = reader.GetString(reader.GetOrdinal("Status"))
                        });
                    }
                }
            }
            return result;
        }

        // File path (upper case) -> (items completed, items in total), for the folder tree.
        public Dictionary<string, int[]> GetProgressByPath()
        {
            var result = new Dictionary<string, int[]>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT p.FilePath, COUNT(i.Id), COALESCE(SUM(CASE WHEN i.Status = 'Completed' THEN 1 ELSE 0 END), 0)
FROM PurchaseOrder p LEFT JOIN PurchaseOrderItem i ON i.PoId = p.Id
GROUP BY p.Id;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result[AppPaths.PoFull(reader.GetString(0)).ToUpperInvariant()] = new[] { reader.GetInt32(2), reader.GetInt32(1) };
                }
            }
            return result;
        }

        public List<PoHistoryEntry> GetHistory(long poId)
        {
            var result = new List<PoHistoryEntry>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(
                "SELECT ChangedOn, ItemLabel, OldQty, NewQty, StatusAfter, ChangedBy FROM PurchaseOrderQtyHistory WHERE PoId = @PoId ORDER BY Id DESC;", conn))
            {
                cmd.Parameters.AddWithValue("@PoId", poId);
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(new PoHistoryEntry
                        {
                            ChangedOn = reader.GetString(0),
                            ItemLabel = reader.GetString(1),
                            OldQty = reader.GetDouble(2),
                            NewQty = reader.GetDouble(3),
                            StatusAfter = reader.GetString(4),
                            ChangedBy = reader.GetString(5)
                        });
                    }
                }
            }
            return result;
        }

        // True when the purchase order has items and every one of them is Completed.
        public bool AllItemsCompleted(long poId)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT COUNT(*), COALESCE(SUM(CASE WHEN Status <> 'Completed' THEN 1 ELSE 0 END), 0)
FROM PurchaseOrderItem WHERE PoId = @PoId;", conn))
            {
                cmd.Parameters.AddWithValue("@PoId", poId);
                using (var reader = cmd.ExecuteReader())
                {
                    reader.Read();
                    return reader.GetInt32(0) > 0 && reader.GetInt32(1) == 0;
                }
            }
        }

        // ---- Update ----------------------------------------------------------

        // Saves new quantities / statuses in one transaction. Whenever the quantity completed changes,
        // the old and the new value are written to the history (with the time and the Windows user).
        public void ApplyChanges(IEnumerable<PoItemChange> changes)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                foreach (var change in changes)
                {
                    long poId;
                    string label, oldStatus;
                    double oldQty;
                    using (var read = new SQLiteCommand(
                        "SELECT PoId, ItemLabel, QtyCompleted, Status FROM PurchaseOrderItem WHERE Id = @Id;", conn, tx))
                    {
                        read.Parameters.AddWithValue("@Id", change.ItemId);
                        using (var reader = read.ExecuteReader())
                        {
                            if (!reader.Read())
                            {
                                continue;
                            }
                            poId = reader.GetInt64(0);
                            label = reader.GetString(1);
                            oldQty = reader.GetDouble(2);
                            oldStatus = reader.GetString(3);
                        }
                    }

                    bool qtyChanged = Math.Abs(oldQty - change.NewQty) > 1e-9;
                    if (change.NewCells != null)
                    {
                        // the text of the row was corrected by hand
                        using (var cells = new SQLiteCommand(
                            "UPDATE PurchaseOrderItem SET Cells = @Cells, ItemLabel = @Label, OrderedQty = @Ordered, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                        {
                            cells.Parameters.AddWithValue("@Cells", string.Join(Separator.ToString(), change.NewCells));
                            cells.Parameters.AddWithValue("@Label", change.NewLabel ?? label);
                            cells.Parameters.AddWithValue("@Ordered", change.NewOrderedQty.HasValue ? (object)change.NewOrderedQty.Value : DBNull.Value);
                            cells.Parameters.AddWithValue("@Now", Now());
                            cells.Parameters.AddWithValue("@Id", change.ItemId);
                            cells.ExecuteNonQuery();
                        }
                        if (change.NewLabel != null)
                        {
                            label = change.NewLabel;
                        }
                    }
                    if (!qtyChanged && oldStatus == change.NewStatus)
                    {
                        continue;
                    }

                    using (var update = new SQLiteCommand(
                        "UPDATE PurchaseOrderItem SET QtyCompleted = @Qty, Status = @Status, UpdatedOn = @Now WHERE Id = @Id;", conn, tx))
                    {
                        update.Parameters.AddWithValue("@Qty", change.NewQty);
                        update.Parameters.AddWithValue("@Status", change.NewStatus);
                        update.Parameters.AddWithValue("@Now", Now());
                        update.Parameters.AddWithValue("@Id", change.ItemId);
                        update.ExecuteNonQuery();
                    }

                    if (qtyChanged)
                    {
                        using (var history = new SQLiteCommand(@"
INSERT INTO PurchaseOrderQtyHistory (PoId, ItemId, ItemLabel, OldQty, NewQty, StatusAfter, ChangedOn, ChangedBy)
VALUES (@PoId, @ItemId, @Label, @Old, @New, @Status, @Now, @By);", conn, tx))
                        {
                            history.Parameters.AddWithValue("@PoId", poId);
                            history.Parameters.AddWithValue("@ItemId", change.ItemId);
                            history.Parameters.AddWithValue("@Label", label);
                            history.Parameters.AddWithValue("@Old", oldQty);
                            history.Parameters.AddWithValue("@New", change.NewQty);
                            history.Parameters.AddWithValue("@Status", change.NewStatus);
                            history.Parameters.AddWithValue("@Now", Now());
                            history.Parameters.AddWithValue("@By", Environment.UserName ?? "");
                            history.ExecuteNonQuery();
                        }
                    }
                }
                tx.Commit();
            }
        }

        // The purchase order is finished: remember where its file was moved to.
        public void MarkCompleted(long poId, string newPath)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(
                "UPDATE PurchaseOrder SET Status = 'Completed', FilePath = @Path, FileName = CASE WHEN FilePath LIKE 'manual:%' THEN FileName ELSE @Name END, CompletedOn = @Now WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Path", AppPaths.PoStored(newPath));
                cmd.Parameters.AddWithValue("@Name", Path.GetFileName(newPath));
                cmd.Parameters.AddWithValue("@Now", Now());
                cmd.Parameters.AddWithValue("@Id", poId);
                cmd.ExecuteNonQuery();
            }
        }

        // ---- Dashboard -------------------------------------------------------

        // Purchase orders received from each client, and how many of them are open or completed.
        public List<PoClientSummary> GetClientSummaries()
        {
            var result = new List<PoClientSummary>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT ClientCode, ClientName, COUNT(*),
       COALESCE(SUM(CASE WHEN Status = 'Open' THEN 1 ELSE 0 END), 0),
       COALESCE(SUM(CASE WHEN Status = 'Completed' THEN 1 ELSE 0 END), 0)
FROM PurchaseOrder
GROUP BY ClientCode, ClientName
ORDER BY ClientName COLLATE NOCASE;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result.Add(new PoClientSummary
                    {
                        ClientCode = reader.GetString(0),
                        ClientName = reader.GetString(1),
                        Total = reader.GetInt32(2),
                        Open = reader.GetInt32(3),
                        Completed = reader.GetInt32(4)
                    });
                }
            }
            return result;
        }

        public List<PoOpenOrderRow> GetOpenOrders()
        {
            var result = new List<PoOpenOrderRow>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT p.Id, p.ClientName, p.FileName, p.FilePath, p.ReceivedOn, COUNT(i.Id),
       COALESCE(SUM(CASE WHEN i.Status = 'Completed' THEN 1 ELSE 0 END), 0)
FROM PurchaseOrder p LEFT JOIN PurchaseOrderItem i ON i.PoId = p.Id
WHERE p.Status = 'Open'
GROUP BY p.Id
ORDER BY p.ReceivedOn, p.Id;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result.Add(new PoOpenOrderRow
                    {
                        PoId = reader.GetInt64(0),
                        ClientName = reader.GetString(1),
                        FileName = reader.GetString(2),
                        FilePath = AppPaths.PoFull(reader.GetString(3)),
                        ReceivedOn = reader.GetString(4),
                        ItemCount = reader.GetInt32(5),
                        CompletedCount = reader.GetInt32(6)
                    });
                }
            }
            return result;
        }

        // Every item of the open purchase orders, once each (the rows of a split item are added up).
        public List<PoDashItem> GetDashboardItems()
        {
            var groups = new Dictionary<string, PoDashItem>();
            var result = new List<PoDashItem>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
SELECT p.Id, p.ClientName, p.FileName, p.FilePath, p.ReceivedOn, COALESCE(o.RowNo, i.RowNo), COALESCE(o.ItemLabel, i.ItemLabel),
       i.Status, i.OrderedQty, i.QtyCompleted, COALESCE(i.SplitFromId, i.Id), COALESCE(o.Cells, i.Cells)
FROM PurchaseOrderItem i
JOIN PurchaseOrder p ON p.Id = i.PoId
LEFT JOIN PurchaseOrderItem o ON o.Id = i.SplitFromId
WHERE p.Status = 'Open'
ORDER BY p.ClientName COLLATE NOCASE, p.Id, COALESCE(o.RowNo, i.RowNo), i.Id;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    string key = reader.GetInt64(0) + ":" + reader.GetInt64(10);
                    PoDashItem item;
                    if (!groups.TryGetValue(key, out item))
                    {
                        item = new PoDashItem
                        {
                            PoId = reader.GetInt64(0),
                            ClientName = reader.GetString(1),
                            FileName = reader.GetString(2),
                            FilePath = AppPaths.PoFull(reader.GetString(3)),
                            ReceivedOn = reader.GetString(4),
                            RowNo = reader.GetInt32(5),
                            ItemLabel = reader.GetString(6),
                            SearchText = reader.GetString(11).Replace(Separator, ' '),
                            Statuses = new List<string>()
                        };
                        groups[key] = item;
                        result.Add(item);
                    }
                    string status = reader.GetString(7);
                    double qty = reader.GetDouble(9);
                    if (!reader.IsDBNull(8))
                    {
                        item.Ordered = (item.Ordered ?? 0) + reader.GetDouble(8);
                    }
                    if (status == PoStatus.Completed) item.Completed += qty;
                    else if (status == PoStatus.InvoiceGenerated) item.Invoiced += qty;
                    else if (status == PoStatus.Dispatched) item.Dispatched += qty;
                    if (!item.Statuses.Contains(status)) item.Statuses.Add(status);
                }
            }
            var order = new List<string>(PoStatus.AllShown);
            foreach (var item in result)
            {
                item.Statuses = item.Statuses.OrderBy(s => order.IndexOf(s)).ToList();
            }
            return result;
        }

        // The items that are not completed yet in the open purchase orders (one purchase order when poId is given).
        public List<PoPendingItemRow> GetPendingItems(long? poId)
        {
            var result = new List<PoPendingItemRow>();
            var sql = @"
SELECT i.PoId, p.ClientName, p.FileName, i.ItemLabel, i.OrderedQty, i.QtyCompleted, i.Status
FROM PurchaseOrderItem i JOIN PurchaseOrder p ON p.Id = i.PoId
WHERE p.Status = 'Open' AND i.Status <> 'Completed'" + (poId.HasValue ? " AND i.PoId = @PoId" : "") + @"
ORDER BY p.ClientName COLLATE NOCASE, p.Id, i.RowNo;";
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                if (poId.HasValue)
                {
                    cmd.Parameters.AddWithValue("@PoId", poId.Value);
                }
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(new PoPendingItemRow
                        {
                            PoId = reader.GetInt64(0),
                            ClientName = reader.GetString(1),
                            FileName = reader.GetString(2),
                            ItemLabel = reader.GetString(3),
                            OrderedQty = reader.IsDBNull(4) ? (double?)null : reader.GetDouble(4),
                            QtyCompleted = reader.GetDouble(5),
                            Status = reader.GetString(6)
                        });
                    }
                }
            }
            return result;
        }

        // ---- Helpers ---------------------------------------------------------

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

        private static string[] SplitCells(string joined)
        {
            return joined.Split(Separator);
        }

        private static PurchaseOrder ReadOrder(SQLiteDataReader r)
        {
            return new PurchaseOrder
            {
                Id = r.GetInt64(r.GetOrdinal("Id")),
                ClientCode = r.GetString(r.GetOrdinal("ClientCode")),
                ClientName = r.GetString(r.GetOrdinal("ClientName")),
                FileName = r.GetString(r.GetOrdinal("FileName")),
                FilePath = AppPaths.PoFull(r.GetString(r.GetOrdinal("FilePath"))),
                Columns = SplitCells(r.GetString(r.GetOrdinal("Columns"))),
                Status = r.GetString(r.GetOrdinal("Status")),
                ReceivedOn = r.GetString(r.GetOrdinal("ReceivedOn")),
                CompletedOn = r.GetString(r.GetOrdinal("CompletedOn")),
                PoNumber = r.GetString(r.GetOrdinal("PoNumber")),
                PoDate = r.GetString(r.GetOrdinal("PoDate"))
            };
        }
    }
}