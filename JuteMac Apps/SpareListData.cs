using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace JuteMac_Apps
{
    // A material type or a process type the user can pick from (Casting, MS, Lathe, Milling ...).
    public class LookupItem
    {
        public long Id { get; set; }
        public string Name { get; set; }
    }

    // One row of the spare list costing sheet.
    // The "auto" values follow the costing sheet:
    //   Raw material rate  = Rate per kg x Weight
    //   Total process cost = sum of the cost entered for every process type
    //   Actual cost        = Raw material rate + Total process cost
    //   Selling price      = Actual cost + (Profit % x Actual cost)
    public class SpareItem
    {
        public long Id { get; set; }
        public long CategoryId { get; set; }
        public string ItemCode { get; set; }
        public string AssemblyName { get; set; }
        public string PartNo { get; set; }
        public string ItemName { get; set; }
        public int Qty { get; set; }
        public string Material { get; set; }

        // Raw material
        public string Specification { get; set; }
        public double RatePerKg { get; set; }
        public double Weight { get; set; }
        public double RawRate { get; set; }

        // Process cost: process type Id -> cost. Process types with no cost are simply absent.
        public Dictionary<long, double> ProcessCosts { get; set; }
        public double TotalProcess { get; set; }

        // Pricing
        public double ActualCost { get; set; }
        public double ProfitPercent { get; set; }
        public double SellingPrice { get; set; }

        public SpareItem()
        {
            ItemCode = "";
            AssemblyName = "";
            PartNo = "";
            ItemName = "";
            Material = "";
            Specification = "";
            Qty = 1;
            ProcessCosts = new Dictionary<long, double>();
        }

        public double GetProcessCost(long processTypeId)
        {
            double value;
            return ProcessCosts.TryGetValue(processTypeId, out value) ? value : 0;
        }

        // Recomputes every calculated field from the entered values.
        public void Recalculate()
        {
            RawRate = Round2(RatePerKg * Weight);
            TotalProcess = Round2(ProcessCosts.Values.Sum());
            ActualCost = Round2(RawRate + TotalProcess);
            SellingPrice = Round2(ActualCost + (ActualCost * ProfitPercent / 100.0));
        }

        private static double Round2(double value)
        {
            return Math.Round(value, 2, MidpointRounding.AwayFromZero);
        }
    }

    // All database access for the spare list (SQLite file). Create / read / update / delete.
    // One line of the "search spare list" window: an item with its selling price.
    // Compares text so that the numbers inside it are compared as numbers (A2 before A10), ignoring upper/lower case.
    public sealed class NaturalText : IComparer<string>
    {
        public static readonly NaturalText Comparer = new NaturalText();

        public int Compare(string x, string y)
        {
            x = (x ?? "").Trim();
            y = (y ?? "").Trim();
            int i = 0, j = 0;
            while (i < x.Length && j < y.Length)
            {
                if (char.IsDigit(x[i]) && char.IsDigit(y[j]))
                {
                    int si = i, sj = j;
                    while (i < x.Length && char.IsDigit(x[i])) i++;
                    while (j < y.Length && char.IsDigit(y[j])) j++;
                    string a = x.Substring(si, i - si).TrimStart('0');
                    string b = y.Substring(sj, j - sj).TrimStart('0');
                    if (a.Length != b.Length) return a.Length < b.Length ? -1 : 1;
                    int c = string.CompareOrdinal(a, b);
                    if (c != 0) return c < 0 ? -1 : 1;
                }
                else
                {
                    int c = char.ToUpperInvariant(x[i]).CompareTo(char.ToUpperInvariant(y[j]));
                    if (c != 0) return c < 0 ? -1 : 1;
                    i++;
                    j++;
                }
            }
            return (x.Length - i).CompareTo(y.Length - j);
        }
    }

    public class SpareSearchRow
    {
        public string CategoryName { get; set; }
        public string AssemblyName { get; set; }
        public string ItemName { get; set; }
        public double SellingPrice { get; set; }
    }

    // Every query is parameterised. The class knows nothing about the user interface,
    // so it can be reused as is when the application moves to WPF.
    public class SpareListRepository
    {
        public static readonly string DbFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data");
        public static readonly string DbPath = Path.Combine(DbFolder, "SpareList.db");

        private const int SchemaVersion = 4;
        private const string MaterialTable = "Material";
        private const string ProcessTypeTable = "ProcessType";
        private const string CategoryTable = "Category";
        private const string DefaultCategoryName = "General";

        private static string ConnectionString
        {
            get { return "Data Source=" + DbPath + ";Version=3;Foreign Keys=True;"; }
        }

        // The category a spare list item belongs to (Pumps, Motors ...). Each category has its own spare list.
        private const string CreateCategoryTableSql = @"
CREATE TABLE IF NOT EXISTS Category (
    Id   INTEGER PRIMARY KEY AUTOINCREMENT,
    Name TEXT NOT NULL UNIQUE COLLATE NOCASE
);";

        // The SpareList table. {0} is the table name: an upgrade builds a new copy of the table and swaps it in.
        // Item Code is optional; it only has to be unique when something is entered (see UX_SpareList_ItemCode).
        private const string SpareListDdl = @"
CREATE TABLE IF NOT EXISTS {0} (
    Id            INTEGER PRIMARY KEY AUTOINCREMENT,
    CategoryId    INTEGER NOT NULL REFERENCES Category (Id),
    ItemCode      TEXT    NOT NULL DEFAULT '',
    AssemblyName  TEXT    NOT NULL DEFAULT '',
    PartNo        TEXT    NOT NULL DEFAULT '',
    ItemName      TEXT    NOT NULL,
    Qty           INTEGER NOT NULL DEFAULT 1,
    Material      TEXT    NOT NULL DEFAULT '',
    Specification TEXT    NOT NULL DEFAULT '',
    RatePerKg     REAL    NOT NULL DEFAULT 0,
    Weight        REAL    NOT NULL DEFAULT 0,
    RawRate       REAL    NOT NULL DEFAULT 0,
    TotalProcess  REAL    NOT NULL DEFAULT 0,
    ActualCost    REAL    NOT NULL DEFAULT 0,
    ProfitPercent REAL    NOT NULL DEFAULT 0,
    SellingPrice  REAL    NOT NULL DEFAULT 0,
    CreatedOn     TEXT    NOT NULL,
    UpdatedOn     TEXT    NOT NULL
);";

        private const string CreateOtherTablesSql = @"
CREATE TABLE IF NOT EXISTS Material (
    Id   INTEGER PRIMARY KEY AUTOINCREMENT,
    Name TEXT NOT NULL UNIQUE COLLATE NOCASE
);

CREATE TABLE IF NOT EXISTS ProcessType (
    Id   INTEGER PRIMARY KEY AUTOINCREMENT,
    Name TEXT NOT NULL UNIQUE COLLATE NOCASE
);

CREATE TABLE IF NOT EXISTS SpareProcessCost (
    SpareId       INTEGER NOT NULL REFERENCES SpareList (Id) ON DELETE CASCADE,
    ProcessTypeId INTEGER NOT NULL REFERENCES ProcessType (Id),
    Cost          REAL    NOT NULL DEFAULT 0,
    PRIMARY KEY (SpareId, ProcessTypeId)
);";

        private const string CreateIndexesSql = @"
CREATE INDEX IF NOT EXISTS IX_SpareList_PartNo   ON SpareList (PartNo);
CREATE INDEX IF NOT EXISTS IX_SpareList_ItemName ON SpareList (ItemName);
CREATE INDEX IF NOT EXISTS IX_SpareList_Assembly ON SpareList (AssemblyName);
CREATE INDEX IF NOT EXISTS IX_SpareList_Category ON SpareList (CategoryId);
CREATE UNIQUE INDEX IF NOT EXISTS UX_SpareList_ItemCode ON SpareList (ItemCode COLLATE NOCASE) WHERE ItemCode <> '';";

        // Moves the data into a copy of the table that has the Category foreign key (and none of the old
        // fixed process columns), then swaps the copy in. {0} is the assembly name column of the old table,
        // or '' when the old table did not have one. Existing items go into the "General" category.
        private const string RebuildCopySql = @"
INSERT INTO SpareList_new
    (Id, CategoryId, ItemCode, AssemblyName, PartNo, ItemName, Qty, Material, Specification, RatePerKg, Weight, RawRate,
     TotalProcess, ActualCost, ProfitPercent, SellingPrice, CreatedOn, UpdatedOn)
SELECT
     Id, (SELECT Id FROM Category WHERE Name = 'General' COLLATE NOCASE), ItemCode, {0}, PartNo, ItemName, Qty, Material, Specification,
     RatePerKg, Weight, RawRate, TotalProcess, ActualCost, ProfitPercent, SellingPrice, CreatedOn, UpdatedOn
FROM SpareList;
DROP TABLE SpareList;
ALTER TABLE SpareList_new RENAME TO SpareList;";

        // Types offered on a brand new database (they can all be extended from the screen).
        private const string SeedSql = @"
INSERT OR IGNORE INTO Material (Name) VALUES ('Casting'), ('MS'), ('ENB'), ('MS Polish');
INSERT OR IGNORE INTO ProcessType (Name) VALUES ('Lathe'), ('Milling'), ('Hobbing'), ('Drill'), ('Tap');";

        // Materials typed in by hand in the earlier version stay available in the list.
        private const string ImportMaterialsSql = @"
INSERT OR IGNORE INTO Material (Name)
SELECT DISTINCT TRIM(Material) FROM SpareList WHERE TRIM(Material) <> '';";

        // The earlier version had a fixed column per process. They are moved into SpareProcessCost.
        private static readonly string[] LegacyProcessColumns = { "Lathe", "Milling", "Hobbing", "Drill", "Tap" };
        private const string LegacyOtherColumn = "OtherProcess";

        private const string HasColumnSql =
            "SELECT COUNT(*) FROM pragma_table_info('SpareList') WHERE name = @Name;";

        private const string InsertSql = @"
INSERT INTO SpareList
    (CategoryId, ItemCode, AssemblyName, PartNo, ItemName, Qty, Material, Specification, RatePerKg, Weight, RawRate,
     TotalProcess, ActualCost, ProfitPercent, SellingPrice, CreatedOn, UpdatedOn)
VALUES
    (@CategoryId, @ItemCode, @AssemblyName, @PartNo, @ItemName, @Qty, @Material, @Specification, @RatePerKg, @Weight, @RawRate,
     @TotalProcess, @ActualCost, @ProfitPercent, @SellingPrice, @Now, @Now);
SELECT last_insert_rowid();";

        private const string UpdateSql = @"
UPDATE SpareList SET
    ItemCode = @ItemCode, AssemblyName = @AssemblyName, PartNo = @PartNo, ItemName = @ItemName, Qty = @Qty,
    Material = @Material, Specification = @Specification, RatePerKg = @RatePerKg,
    Weight = @Weight, RawRate = @RawRate, TotalProcess = @TotalProcess,
    ActualCost = @ActualCost, ProfitPercent = @ProfitPercent,
    SellingPrice = @SellingPrice, UpdatedOn = @Now
WHERE Id = @Id;";

        private const string DeleteCostsSql = "DELETE FROM SpareProcessCost WHERE SpareId = @Id;";
        private const string InsertCostSql =
            "INSERT INTO SpareProcessCost (SpareId, ProcessTypeId, Cost) VALUES (@SpareId, @ProcessTypeId, @Cost);";
        private const string DeleteSql = "DELETE FROM SpareList WHERE Id = @Id;";
        private const string SelectByIdSql = "SELECT * FROM SpareList WHERE Id = @Id;";
        private const string SelectCostsSql = "SELECT SpareId, ProcessTypeId, Cost FROM SpareProcessCost;";
        private const string SelectCostsByIdSql =
            "SELECT SpareId, ProcessTypeId, Cost FROM SpareProcessCost WHERE SpareId = @Id;";
        private const string CountSql = "SELECT COUNT(*) FROM SpareList WHERE CategoryId = @CategoryId;";
        private const string CodeExistsSql =
            "SELECT COUNT(*) FROM SpareList WHERE ItemCode = @ItemCode COLLATE NOCASE AND Id <> @Id;";

        // Creates the folder, the database file and the tables when they do not exist yet,
        // and upgrades a database made by the earlier version.
        public void EnsureDatabase()
        {
            Directory.CreateDirectory(DbFolder);
            using (var conn = Open())
            {
                Execute(conn, null, CreateCategoryTableSql);
                Execute(conn, null, string.Format(SpareListDdl, "SpareList"));
                Execute(conn, null, CreateOtherTablesSql);
                Execute(conn, null, SeedSql);

                var version = Convert.ToInt32(Scalar(conn, null, "PRAGMA user_version;"), CultureInfo.InvariantCulture);
                if (version < SchemaVersion)
                {
                    // Foreign keys must be off while the table is swapped (SQLite ignores this inside a transaction).
                    Execute(conn, null, "PRAGMA foreign_keys = OFF;");
                    try
                    {
                        using (var tx = conn.BeginTransaction())
                        {
                            if (version < 2)
                            {
                                MigrateLegacyProcessColumns(conn, tx);
                                Execute(conn, tx, ImportMaterialsSql);
                            }
                            if (!ColumnExists(conn, tx, "CategoryId"))
                            {
                                RebuildSpareListTable(conn, tx);
                            }
                            tx.Commit();
                        }
                    }
                    finally
                    {
                        Execute(conn, null, "PRAGMA foreign_keys = ON;");
                    }
                    Execute(conn, null, "PRAGMA user_version = " + SchemaVersion.ToString(CultureInfo.InvariantCulture) + ";");
                }
                Execute(conn, null, CreateIndexesSql);
            }
        }

        // Upgrades an older SpareList table to the current layout, keeping every item.
        private static void RebuildSpareListTable(SQLiteConnection conn, SQLiteTransaction tx)
        {
            var hasRows = Convert.ToInt32(Scalar(conn, tx, "SELECT COUNT(*) FROM SpareList;"), CultureInfo.InvariantCulture) > 0;
            if (hasRows)
            {
                Execute(conn, tx, "INSERT OR IGNORE INTO Category (Name) VALUES ('" + DefaultCategoryName + "');");
            }
            var assemblyColumn = ColumnExists(conn, tx, "AssemblyName") ? "AssemblyName" : "''";
            Execute(conn, tx, string.Format(SpareListDdl, "SpareList_new"));
            Execute(conn, tx, string.Format(RebuildCopySql, assemblyColumn));
        }

        private static void MigrateLegacyProcessColumns(SQLiteConnection conn, SQLiteTransaction tx)
        {
            if (!ColumnExists(conn, tx, "Lathe"))
            {
                return;     // new database, nothing to move
            }

            foreach (var column in LegacyProcessColumns)
            {
                MoveLegacyColumn(conn, tx, column, column);
            }
            if (ColumnExists(conn, tx, LegacyOtherColumn))
            {
                var hasOther = Convert.ToInt32(
                    Scalar(conn, tx, "SELECT COUNT(*) FROM SpareList WHERE " + LegacyOtherColumn + " <> 0;"),
                    CultureInfo.InvariantCulture) > 0;
                if (hasOther)
                {
                    Execute(conn, tx, "INSERT OR IGNORE INTO ProcessType (Name) VALUES ('Other');");
                    MoveLegacyColumn(conn, tx, LegacyOtherColumn, "Other");
                }
            }
        }

        // column names come from the constants above, never from user input
        private static void MoveLegacyColumn(SQLiteConnection conn, SQLiteTransaction tx, string column, string processName)
        {
            var sql = "INSERT OR IGNORE INTO SpareProcessCost (SpareId, ProcessTypeId, Cost) " +
                      "SELECT s.Id, p.Id, s." + column + " FROM SpareList s " +
                      "JOIN ProcessType p ON p.Name = '" + processName + "' COLLATE NOCASE " +
                      "WHERE s." + column + " <> 0;";
            Execute(conn, tx, sql);
        }

        private static bool ColumnExists(SQLiteConnection conn, SQLiteTransaction tx, string name)
        {
            using (var cmd = new SQLiteCommand(HasColumnSql, conn, tx))
            {
                cmd.Parameters.AddWithValue("@Name", name);
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
        }

        // ---- Material and process types -------------------------------------

        public List<LookupItem> GetMaterials()
        {
            return GetLookup(MaterialTable, "Name");
        }

        public List<LookupItem> GetProcessTypes()
        {
            return GetLookup(ProcessTypeTable, "Id");
        }

        // The distinct assembly names in use (for the suggestions in the entry form).
        public List<string> GetAssemblyNames(long categoryId)
        {
            var result = new List<string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(
                "SELECT AssemblyName FROM SpareList WHERE AssemblyName <> '' AND CategoryId = @CategoryId " +
                "GROUP BY AssemblyName COLLATE NOCASE ORDER BY AssemblyName COLLATE NOCASE;", conn))
            {
                cmd.Parameters.AddWithValue("@CategoryId", categoryId);
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(reader.GetString(0));
                    }
                }
            }
            return result;
        }

        // The assembly names of one category, or of every category when categoryId is 0.
        public List<string> GetAssemblyNamesOfAny(long categoryId)
        {
            var result = new List<string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(
                "SELECT AssemblyName FROM SpareList WHERE AssemblyName <> '' AND (@CategoryId = 0 OR CategoryId = @CategoryId) " +
                "GROUP BY AssemblyName COLLATE NOCASE ORDER BY AssemblyName COLLATE NOCASE;", conn))
            {
                cmd.Parameters.AddWithValue("@CategoryId", categoryId);
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(reader.GetString(0));
                    }
                }
            }
            return result;
        }

        // Items with their selling price for the quotation's search window. categoryId 0 = every category,
        // an empty assembly = every assembly; the item name is searched anywhere in the name, ignoring capitals.
        public List<SpareSearchRow> SearchPrices(long categoryId, string assemblyName, string itemName)
        {
            var sql = new StringBuilder(
                "SELECT c.Name, s.AssemblyName, s.ItemName, s.SellingPrice FROM SpareList s " +
                "JOIN Category c ON c.Id = s.CategoryId WHERE (@CategoryId = 0 OR s.CategoryId = @CategoryId)");
            bool byAssembly = !string.IsNullOrWhiteSpace(assemblyName);
            bool byName = !string.IsNullOrWhiteSpace(itemName);
            if (byAssembly)
            {
                sql.Append(" AND s.AssemblyName = @AssemblyName COLLATE NOCASE");
            }
            if (byName)
            {
                sql.Append(" AND s.ItemName LIKE @ItemName ESCAPE '\\'");
            }
            sql.Append(" ORDER BY s.AssemblyName COLLATE NOCASE, c.Name COLLATE NOCASE, s.ItemName COLLATE NOCASE;");

            var result = new List<SpareSearchRow>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(sql.ToString(), conn))
            {
                cmd.Parameters.AddWithValue("@CategoryId", categoryId);
                if (byAssembly)
                {
                    cmd.Parameters.AddWithValue("@AssemblyName", assemblyName.Trim());
                }
                if (byName)
                {
                    cmd.Parameters.AddWithValue("@ItemName", Like(itemName));
                }
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        result.Add(new SpareSearchRow
                        {
                            CategoryName = reader.GetString(0),
                            AssemblyName = reader.GetString(1),
                            ItemName = reader.GetString(2),
                            SellingPrice = reader.GetDouble(3)
                        });
                    }
                }
            }
            return result;
        }

        public List<LookupItem> GetCategories()
        {
            return GetLookup(CategoryTable, "Id");
        }

        public bool CategoryExists(string name)
        {
            return LookupExists(CategoryTable, name);
        }

        public long AddCategory(string name)
        {
            return AddLookup(CategoryTable, name);
        }

        public bool MaterialExists(string name)
        {
            return LookupExists(MaterialTable, name);
        }

        public bool ProcessTypeExists(string name)
        {
            return LookupExists(ProcessTypeTable, name);
        }

        public long AddMaterial(string name)
        {
            return AddLookup(MaterialTable, name);
        }

        public long AddProcessType(string name)
        {
            return AddLookup(ProcessTypeTable, name);
        }

        // table and order column are constants chosen above, never user input
        private List<LookupItem> GetLookup(string table, string orderBy)
        {
            var result = new List<LookupItem>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT Id, Name FROM " + table + " ORDER BY " + orderBy + ";", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result.Add(new LookupItem { Id = reader.GetInt64(0), Name = reader.GetString(1) });
                }
            }
            return result;
        }

        private bool LookupExists(string table, string name)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM " + table + " WHERE Name = @Name COLLATE NOCASE;", conn))
            {
                cmd.Parameters.AddWithValue("@Name", name.Trim());
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
        }

        private long AddLookup(string table, string name)
        {
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand("INSERT INTO " + table + " (Name) VALUES (@Name);", conn))
                {
                    cmd.Parameters.AddWithValue("@Name", name.Trim());
                    cmd.ExecuteNonQuery();
                }
                return Convert.ToInt64(Scalar(conn, null, "SELECT last_insert_rowid();"), CultureInfo.InvariantCulture);
            }
        }

        // ---- Create ----------------------------------------------------------

        // Saves a new item and its process costs, and returns its new Id.
        public long Insert(SpareItem item)
        {
            if (item.CategoryId <= 0)
            {
                throw new InvalidOperationException("Choose a category before adding an item.");
            }
            item.Recalculate();
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                long id;
                using (var cmd = new SQLiteCommand(InsertSql, conn, tx))
                {
                    AddItemParameters(cmd, item);
                    cmd.Parameters.AddWithValue("@CategoryId", item.CategoryId);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    id = Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
                }
                SaveCosts(conn, tx, id, item);
                tx.Commit();
                return id;
            }
        }

        // ---- Read ------------------------------------------------------------

        public SpareItem GetById(long id)
        {
            using (var conn = Open())
            {
                SpareItem item;
                using (var cmd = new SQLiteCommand(SelectByIdSql, conn))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    using (var reader = cmd.ExecuteReader())
                    {
                        item = reader.Read() ? ReadItem(reader) : null;
                    }
                }
                if (item != null)
                {
                    using (var cmd = new SQLiteCommand(SelectCostsByIdSql, conn))
                    {
                        cmd.Parameters.AddWithValue("@Id", id);
                        using (var reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                item.ProcessCosts[reader.GetInt64(1)] = reader.GetDouble(2);
                            }
                        }
                    }
                }
                return item;
            }
        }

        // Returns the items of one category. Item Code, Part No. and Item Name filters match text anywhere in the value;
        // the Assembly Name filter is an exact (case-insensitive) match. An empty filter matches everything.
        public List<SpareItem> GetAll(long categoryId, string itemCodeFilter, string assemblyFilter, string partNoFilter, string itemNameFilter)
        {
            var sql = new StringBuilder("SELECT * FROM SpareList WHERE CategoryId = @CategoryId");
            if (!string.IsNullOrWhiteSpace(itemCodeFilter))
            {
                sql.Append(" AND ItemCode LIKE @ItemCode ESCAPE '\\'");
            }
            if (!string.IsNullOrWhiteSpace(assemblyFilter))
            {
                sql.Append(" AND AssemblyName = @AssemblyName COLLATE NOCASE");
            }
            if (!string.IsNullOrWhiteSpace(partNoFilter))
            {
                sql.Append(" AND PartNo LIKE @PartNo ESCAPE '\\'");
            }
            if (!string.IsNullOrWhiteSpace(itemNameFilter))
            {
                sql.Append(" AND ItemName LIKE @ItemName ESCAPE '\\'");
            }
            sql.Append(" ORDER BY Id;");

            var result = new List<SpareItem>();
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand(sql.ToString(), conn))
                {
                    cmd.Parameters.AddWithValue("@CategoryId", categoryId);
                    if (!string.IsNullOrWhiteSpace(itemCodeFilter))
                    {
                        cmd.Parameters.AddWithValue("@ItemCode", Like(itemCodeFilter));
                    }
                    if (!string.IsNullOrWhiteSpace(assemblyFilter))
                    {
                        cmd.Parameters.AddWithValue("@AssemblyName", assemblyFilter.Trim());
                    }
                    if (!string.IsNullOrWhiteSpace(partNoFilter))
                    {
                        cmd.Parameters.AddWithValue("@PartNo", Like(partNoFilter));
                    }
                    if (!string.IsNullOrWhiteSpace(itemNameFilter))
                    {
                        cmd.Parameters.AddWithValue("@ItemName", Like(itemNameFilter));
                    }
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            result.Add(ReadItem(reader));
                        }
                    }
                }

                // Sorted by Assembly Name, then Part No. (numbers inside the text count as numbers: 2 before 10), then in the order entered.
                result = result.OrderBy(i => i.AssemblyName ?? "", NaturalText.Comparer)
                               .ThenBy(i => i.PartNo ?? "", NaturalText.Comparer)
                               .ThenBy(i => i.Id).ToList();

                // Attach the process costs (one extra query for the whole list).
                var byId = result.ToDictionary(i => i.Id);
                using (var cmd = new SQLiteCommand(SelectCostsSql, conn))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        SpareItem owner;
                        if (byId.TryGetValue(reader.GetInt64(0), out owner))
                        {
                            owner.ProcessCosts[reader.GetInt64(1)] = reader.GetDouble(2);
                        }
                    }
                }
            }
            return result;
        }

        public int Count(long categoryId)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(CountSql, conn))
            {
                cmd.Parameters.AddWithValue("@CategoryId", categoryId);
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
            }
        }

        // True if another item (not excludeId) already uses this Item Code.
        public bool ItemCodeExists(string itemCode, long excludeId)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(CodeExistsSql, conn))
            {
                cmd.Parameters.AddWithValue("@ItemCode", itemCode);
                cmd.Parameters.AddWithValue("@Id", excludeId);
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
        }

        // ---- Update ----------------------------------------------------------

        public void Update(SpareItem item)
        {
            item.Recalculate();
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                using (var cmd = new SQLiteCommand(UpdateSql, conn, tx))
                {
                    AddItemParameters(cmd, item);
                    cmd.Parameters.AddWithValue("@Id", item.Id);
                    cmd.Parameters.AddWithValue("@Now", Now());
                    if (cmd.ExecuteNonQuery() == 0)
                    {
                        throw new InvalidOperationException("This item no longer exists in the database.");
                    }
                }
                SaveCosts(conn, tx, item.Id, item);
                tx.Commit();
            }
        }

        // ---- Delete ----------------------------------------------------------

        // Returns true if a row was deleted.
        public bool Delete(long id)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction())
            {
                using (var cmd = new SQLiteCommand(DeleteCostsSql, conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    cmd.ExecuteNonQuery();
                }
                bool deleted;
                using (var cmd = new SQLiteCommand(DeleteSql, conn, tx))
                {
                    cmd.Parameters.AddWithValue("@Id", id);
                    deleted = cmd.ExecuteNonQuery() > 0;
                }
                tx.Commit();
                return deleted;
            }
        }

        // ---- Helpers ---------------------------------------------------------

        private static SQLiteConnection Open()
        {
            var conn = new SQLiteConnection(ConnectionString);
            conn.Open();
            return conn;
        }

        private static void Execute(SQLiteConnection conn, SQLiteTransaction tx, string sql)
        {
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.ExecuteNonQuery();
            }
        }

        private static object Scalar(SQLiteConnection conn, SQLiteTransaction tx, string sql)
        {
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                return cmd.ExecuteScalar();
            }
        }

        // Replaces the saved process costs of an item with the ones on the item (zero costs are not stored).
        private static void SaveCosts(SQLiteConnection conn, SQLiteTransaction tx, long id, SpareItem item)
        {
            using (var cmd = new SQLiteCommand(DeleteCostsSql, conn, tx))
            {
                cmd.Parameters.AddWithValue("@Id", id);
                cmd.ExecuteNonQuery();
            }
            foreach (var pair in item.ProcessCosts)
            {
                if (pair.Value == 0)
                {
                    continue;
                }
                using (var cmd = new SQLiteCommand(InsertCostSql, conn, tx))
                {
                    cmd.Parameters.AddWithValue("@SpareId", id);
                    cmd.Parameters.AddWithValue("@ProcessTypeId", pair.Key);
                    cmd.Parameters.AddWithValue("@Cost", pair.Value);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        private static string Now()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        // Turns what the user typed into a "contains" pattern; % and _ typed by the user are taken literally.
        private static string Like(string text)
        {
            var escaped = text.Trim().Replace("\\", "\\\\").Replace("%", "\\%").Replace("_", "\\_");
            return "%" + escaped + "%";
        }

        private static void AddItemParameters(SQLiteCommand cmd, SpareItem item)
        {
            cmd.Parameters.AddWithValue("@ItemCode", item.ItemCode ?? "");
            cmd.Parameters.AddWithValue("@AssemblyName", item.AssemblyName ?? "");
            cmd.Parameters.AddWithValue("@PartNo", item.PartNo ?? "");
            cmd.Parameters.AddWithValue("@ItemName", item.ItemName);
            cmd.Parameters.AddWithValue("@Qty", item.Qty);
            cmd.Parameters.AddWithValue("@Material", item.Material ?? "");
            cmd.Parameters.AddWithValue("@Specification", item.Specification ?? "");
            cmd.Parameters.AddWithValue("@RatePerKg", item.RatePerKg);
            cmd.Parameters.AddWithValue("@Weight", item.Weight);
            cmd.Parameters.AddWithValue("@RawRate", item.RawRate);
            cmd.Parameters.AddWithValue("@TotalProcess", item.TotalProcess);
            cmd.Parameters.AddWithValue("@ActualCost", item.ActualCost);
            cmd.Parameters.AddWithValue("@ProfitPercent", item.ProfitPercent);
            cmd.Parameters.AddWithValue("@SellingPrice", item.SellingPrice);
        }

        private static SpareItem ReadItem(SQLiteDataReader r)
        {
            return new SpareItem
            {
                Id = r.GetInt64(r.GetOrdinal("Id")),
                CategoryId = r.GetInt64(r.GetOrdinal("CategoryId")),
                ItemCode = r.GetString(r.GetOrdinal("ItemCode")),
                AssemblyName = r.GetString(r.GetOrdinal("AssemblyName")),
                PartNo = r.GetString(r.GetOrdinal("PartNo")),
                ItemName = r.GetString(r.GetOrdinal("ItemName")),
                Qty = r.GetInt32(r.GetOrdinal("Qty")),
                Material = r.GetString(r.GetOrdinal("Material")),
                Specification = r.GetString(r.GetOrdinal("Specification")),
                RatePerKg = r.GetDouble(r.GetOrdinal("RatePerKg")),
                Weight = r.GetDouble(r.GetOrdinal("Weight")),
                RawRate = r.GetDouble(r.GetOrdinal("RawRate")),
                TotalProcess = r.GetDouble(r.GetOrdinal("TotalProcess")),
                ActualCost = r.GetDouble(r.GetOrdinal("ActualCost")),
                ProfitPercent = r.GetDouble(r.GetOrdinal("ProfitPercent")),
                SellingPrice = r.GetDouble(r.GetOrdinal("SellingPrice"))
            };
        }
    }
}