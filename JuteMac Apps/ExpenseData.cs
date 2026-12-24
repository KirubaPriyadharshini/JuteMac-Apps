using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.Linq;

namespace JuteMac_Apps
{
    // One line of the expense tracker: money received (Income) or paid out (Spent).
    public class ExpenseEntry
    {
        public long Id { get; set; }
        public DateTime EntryDate { get; set; }
        public string BillNo { get; set; }
        public string PartyName { get; set; }
        public string Description { get; set; }
        public string PayMode { get; set; }         // Cash, Cheque, Bank Transfer or UPI
        public string RefId { get; set; }           // cheque number or transaction id
        public bool IsIncome { get; set; }
        public double Amount { get; set; }          // always positive; IsIncome says which way the money went

        public ExpenseEntry()
        {
            EntryDate = DateTime.Today;
            BillNo = "";
            PartyName = "";
            Description = "";
            PayMode = ExpenseRepository.Cash;
            RefId = "";
        }

        public double Signed { get { return IsIncome ? Amount : -Amount; } }
    }

    public class ExpenseFilter
    {
        public DateTime? From { get; set; }
        public DateTime? To { get; set; }
        public string Party { get; set; }
        public string BillNo { get; set; }
        public string Description { get; set; }
        public string PayMode { get; set; }
        public string RefId { get; set; }
    }

    // Expense tracker table in the application's one database file (SpareList.db).
    public class ExpenseRepository
    {
        public const string Cash = "Cash";
        public const string Cheque = "Cheque";
        public const string Upi = "UPI";
        public const string BankTransfer = "BankTransfer";
        public static readonly string[] PayModes = { Cash, Cheque, Upi, BankTransfer };

        private const string CreateSql = @"
CREATE TABLE IF NOT EXISTS Expense (
    Id          INTEGER PRIMARY KEY AUTOINCREMENT,
    EntryDate   TEXT NOT NULL,
    BillNo      TEXT NOT NULL DEFAULT '',
    PartyName   TEXT NOT NULL DEFAULT '',
    Description TEXT NOT NULL DEFAULT '',
    PayMode     TEXT NOT NULL DEFAULT 'Cash' CHECK (PayMode IN ('Cash', 'Cheque', 'UPI', 'BankTransfer')),
    RefId       TEXT NOT NULL DEFAULT '',
    IsIncome    INTEGER NOT NULL DEFAULT 0,
    Amount      REAL NOT NULL CHECK (Amount > 0),
    CreatedOn   TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS IX_Expense_Date ON Expense (EntryDate);";

        private static string ConnectionString
        {
            get { return "Data Source=" + SpareListRepository.DbPath + ";Version=3;"; }
        }

        private static SQLiteConnection Open()
        {
            var conn = new SQLiteConnection(ConnectionString);
            conn.Open();
            return conn;
        }

        public void EnsureDatabase()
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(CreateSql, conn))
            {
                cmd.ExecuteNonQuery();
            }
        }

        private static string Day(DateTime d)
        {
            return d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        // Oldest first, so the serial numbers run in the order of the dates.
        public List<ExpenseEntry> Search(ExpenseFilter f)
        {
            var result = new List<ExpenseEntry>();
            var sql = "SELECT Id, EntryDate, BillNo, PartyName, Description, PayMode, RefId, IsIncome, Amount FROM Expense WHERE 1 = 1";
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(conn))
            {
                if (f != null)
                {
                    if (f.From.HasValue)
                    {
                        sql += " AND EntryDate >= @From";
                        cmd.Parameters.AddWithValue("@From", Day(f.From.Value));
                    }
                    if (f.To.HasValue)
                    {
                        sql += " AND EntryDate <= @To";
                        cmd.Parameters.AddWithValue("@To", Day(f.To.Value));
                    }
                    if (!string.IsNullOrWhiteSpace(f.Party))
                    {
                        sql += " AND PartyName LIKE @Party ESCAPE '\\'";
                        cmd.Parameters.AddWithValue("@Party", "%" + Escape(f.Party.Trim()) + "%");
                    }
                    if (!string.IsNullOrWhiteSpace(f.BillNo))
                    {
                        sql += " AND BillNo LIKE @Bill ESCAPE '\\'";
                        cmd.Parameters.AddWithValue("@Bill", "%" + Escape(f.BillNo.Trim()) + "%");
                    }
                    if (!string.IsNullOrWhiteSpace(f.PayMode))
                    {
                        sql += " AND PayMode = @Mode";
                        cmd.Parameters.AddWithValue("@Mode", f.PayMode.Trim());
                    }
                    if (!string.IsNullOrWhiteSpace(f.RefId))
                    {
                        sql += " AND RefId LIKE @Ref ESCAPE '\\'";
                        cmd.Parameters.AddWithValue("@Ref", "%" + Escape(f.RefId.Trim()) + "%");
                    }
                    if (!string.IsNullOrWhiteSpace(f.Description))
                    {
                        sql += " AND Description LIKE @Desc ESCAPE '\\'";
                        cmd.Parameters.AddWithValue("@Desc", "%" + Escape(f.Description.Trim()) + "%");
                    }
                }
                cmd.CommandText = sql + " ORDER BY EntryDate, Id;";
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        DateTime d;
                        DateTime.TryParseExact(r.GetString(1), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
                        result.Add(new ExpenseEntry
                        {
                            Id = r.GetInt64(0),
                            EntryDate = d,
                            BillNo = r.GetString(2),
                            PartyName = r.GetString(3),
                            Description = r.GetString(4),
                            PayMode = r.GetString(5),
                            RefId = r.GetString(6),
                            IsIncome = r.GetInt32(7) != 0,
                            Amount = r.GetDouble(8)
                        });
                    }
                }
            }
            return result;
        }

        // Income minus spent over every entry, whatever the filters are.
        public double GetOverallBalance()
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT COALESCE(SUM(CASE WHEN IsIncome <> 0 THEN Amount ELSE -Amount END), 0) FROM Expense;", conn))
            {
                return Convert.ToDouble(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
            }
        }

        private static string Escape(string text)
        {
            return text.Replace("\\", "\\\\").Replace("%", "\\%").Replace("_", "\\_");
        }

        // Names for the party drop-down: the parties of this tracker and the contacts (clients, vendors, suppliers).
        public List<string> GetPartyNames()
        {
            var names = new List<string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT DISTINCT PartyName FROM Expense WHERE PartyName <> '';", conn))
            using (var r = cmd.ExecuteReader())
            {
                while (r.Read())
                {
                    names.Add(r.GetString(0));
                }
            }
            foreach (PartyKind kind in Enum.GetValues(typeof(PartyKind)))
            {
                try
                {
                    var repo = new PartyRepository(kind);
                    repo.EnsureDatabase();
                    names.AddRange(repo.GetAll().Select(p => p.Name));
                }
                catch
                {
                    // the contacts are only a help for the list
                }
            }
            return names.Where(n => !string.IsNullOrWhiteSpace(n)).Select(n => n.Trim())
                        .Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList();
        }

        public List<string> GetUsedPartyNames()
        {
            var names = new List<string>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT DISTINCT PartyName FROM Expense WHERE PartyName <> '' ORDER BY PartyName COLLATE NOCASE;", conn))
            using (var r = cmd.ExecuteReader())
            {
                while (r.Read())
                {
                    names.Add(r.GetString(0));
                }
            }
            return names;
        }

        public void Add(ExpenseEntry e)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
INSERT INTO Expense (EntryDate, BillNo, PartyName, Description, PayMode, RefId, IsIncome, Amount, CreatedOn)
VALUES (@Date, @Bill, @Party, @Desc, @Mode, @Ref, @Income, @Amount, @Now);", conn))
            {
                Fill(cmd, e);
                cmd.Parameters.AddWithValue("@Now", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
                cmd.ExecuteNonQuery();
            }
        }

        public void Update(ExpenseEntry e)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(@"
UPDATE Expense SET EntryDate = @Date, BillNo = @Bill, PartyName = @Party, Description = @Desc, PayMode = @Mode,
                   RefId = @Ref, IsIncome = @Income, Amount = @Amount WHERE Id = @Id;", conn))
            {
                Fill(cmd, e);
                cmd.Parameters.AddWithValue("@Id", e.Id);
                cmd.ExecuteNonQuery();
            }
        }

        public void Delete(long id)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("DELETE FROM Expense WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Id", id);
                cmd.ExecuteNonQuery();
            }
        }

        private static void Fill(SQLiteCommand cmd, ExpenseEntry e)
        {
            cmd.Parameters.AddWithValue("@Date", Day(e.EntryDate));
            cmd.Parameters.AddWithValue("@Bill", (e.BillNo ?? "").Trim());
            cmd.Parameters.AddWithValue("@Party", (e.PartyName ?? "").Trim());
            cmd.Parameters.AddWithValue("@Desc", (e.Description ?? "").Trim());
            cmd.Parameters.AddWithValue("@Mode", e.PayMode ?? Cash);
            cmd.Parameters.AddWithValue("@Ref", (e.RefId ?? "").Trim());
            cmd.Parameters.AddWithValue("@Income", e.IsIncome ? 1 : 0);
            cmd.Parameters.AddWithValue("@Amount", e.Amount);
        }
    }
}