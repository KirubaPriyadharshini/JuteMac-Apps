using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using System.IO;

namespace JuteMac_Apps
{
    // The three kinds of contact. They live in the spare list database (SpareList.db), the application's only
    // database file, but each kind has its own table and its own ID series:
    //   Client   -> table Client   -> CL001, CL002 ...
    //   Vendor   -> table Vendor   -> V001,  V002 ...
    //   Supplier -> table Supplier -> S001,  S002 ...
    public enum PartyKind
    {
        Client,
        Vendor,
        Supplier
    }

    public static class PartyKinds
    {
        public static readonly PartyKind[] All = { PartyKind.Client, PartyKind.Vendor, PartyKind.Supplier };

        public static string Title(PartyKind kind)
        {
            switch (kind)
            {
                case PartyKind.Vendor: return "Vendor";
                case PartyKind.Supplier: return "Supplier";
                default: return "Client";
            }
        }

        public static string Plural(PartyKind kind)
        {
            return Title(kind) + "s";
        }

        public static string Prefix(PartyKind kind)
        {
            switch (kind)
            {
                case PartyKind.Vendor: return "V";
                case PartyKind.Supplier: return "S";
                default: return "CL";
            }
        }

        // The first version kept each kind in its own file (Clients.db ...); only used to bring that data over.
        public static string LegacyFileName(PartyKind kind)
        {
            return Plural(kind) + ".db";
        }
    }

    // One client, vendor or supplier.
    public class Party
    {
        public long Id { get; set; }
        public PartyKind Kind { get; set; }
        public string Name { get; set; }
        public string Phone { get; set; }
        public string Email { get; set; }
        public string AddressLine1 { get; set; }
        public string AddressLine2 { get; set; }
        public string District { get; set; }
        public string State { get; set; }
        public string Country { get; set; }
        public string Pincode { get; set; }

        // The address fields above are the office address (mandatory). The mill address is optional.
        public string MillAddressLine1 { get; set; }
        public string MillAddressLine2 { get; set; }
        public string MillDistrict { get; set; }
        public string MillState { get; set; }
        public string MillCountry { get; set; }
        public string MillPincode { get; set; }

        public string GstNo { get; set; }
        public string AdditionalInfo { get; set; }      // phone numbers of the executives of the organisation

        public Party()
        {
            Name = "";
            Phone = "";
            Email = "";
            AddressLine1 = "";
            AddressLine2 = "";
            District = "";
            State = "";
            Country = "";
            Pincode = "";
            MillAddressLine1 = "";
            MillAddressLine2 = "";
            MillDistrict = "";
            MillState = "";
            MillCountry = "";
            MillPincode = "";
            GstNo = "";
            AdditionalInfo = "";
        }

        // True when a mill address has been entered.
        public bool HasMillAddress
        {
            get
            {
                return MillAddressLine1.Length > 0 || MillAddressLine2.Length > 0 || MillDistrict.Length > 0 ||
                       MillState.Length > 0 || MillPincode.Length > 0;
            }
        }

        // CL001, V001, S001 ... (0 = not saved yet)
        public string Code
        {
            get
            {
                return Id <= 0 ? "" : PartyKinds.Prefix(Kind) + Id.ToString("D3", CultureInfo.InvariantCulture);
            }
        }
    }

    // All database access for one kind of contact (create / read / update / delete).
    // Every query is parameterised. No user interface code in here, so it can move to WPF unchanged.
    public class PartyRepository
    {
        // The second version kept all three tables in this file; only used to bring that data over.
        private const string PreviousContactsFile = "Contacts.db";

        private readonly PartyKind kind;
        private readonly string dbPath;
        private readonly string table;      // Client, Vendor or Supplier: a constant, never user input

        public PartyRepository(PartyKind kind)
        {
            this.kind = kind;
            dbPath = SpareListRepository.DbPath;
            table = PartyKinds.Title(kind);
        }

        public string DbFilePath
        {
            get { return dbPath; }
        }

        // AUTOINCREMENT: a number is never used twice, even after the last record is deleted.
        private const string CreateTableSql = @"
CREATE TABLE IF NOT EXISTS {0} (
    Id             INTEGER PRIMARY KEY AUTOINCREMENT,
    Name           TEXT NOT NULL UNIQUE COLLATE NOCASE,
    Phone          TEXT NOT NULL DEFAULT '',
    Email          TEXT NOT NULL DEFAULT '',
    AddressLine1   TEXT NOT NULL DEFAULT '',
    AddressLine2   TEXT NOT NULL DEFAULT '',
    District       TEXT NOT NULL DEFAULT '',
    State          TEXT NOT NULL DEFAULT '',
    Country        TEXT NOT NULL DEFAULT '',
    Pincode        TEXT NOT NULL DEFAULT '',
    MillAddressLine1 TEXT NOT NULL DEFAULT '',
    MillAddressLine2 TEXT NOT NULL DEFAULT '',
    MillDistrict   TEXT NOT NULL DEFAULT '',
    MillState      TEXT NOT NULL DEFAULT '',
    MillCountry    TEXT NOT NULL DEFAULT '',
    MillPincode    TEXT NOT NULL DEFAULT '',
    GstNo          TEXT NOT NULL DEFAULT '',
    AdditionalInfo TEXT NOT NULL DEFAULT '',
    CreatedOn      TEXT NOT NULL,
    UpdatedOn      TEXT NOT NULL
);";

        private const string InsertSql = @"
INSERT INTO {0}
    (Name, Phone, Email, AddressLine1, AddressLine2, District, State, Country, Pincode,
     MillAddressLine1, MillAddressLine2, MillDistrict, MillState, MillCountry, MillPincode,
     GstNo, AdditionalInfo, CreatedOn, UpdatedOn)
VALUES
    (@Name, @Phone, @Email, @AddressLine1, @AddressLine2, @District, @State, @Country, @Pincode,
     @MillAddressLine1, @MillAddressLine2, @MillDistrict, @MillState, @MillCountry, @MillPincode,
     @GstNo, @AdditionalInfo, @Now, @Now);
SELECT last_insert_rowid();";

        private const string UpdateSql = @"
UPDATE {0} SET
    Name = @Name, Phone = @Phone, Email = @Email, AddressLine1 = @AddressLine1, AddressLine2 = @AddressLine2,
    District = @District, State = @State, Country = @Country, Pincode = @Pincode,
    MillAddressLine1 = @MillAddressLine1, MillAddressLine2 = @MillAddressLine2, MillDistrict = @MillDistrict,
    MillState = @MillState, MillCountry = @MillCountry, MillPincode = @MillPincode,
    GstNo = @GstNo, AdditionalInfo = @AdditionalInfo,
    UpdatedOn = @Now
WHERE Id = @Id;";

        public void EnsureDatabase()
        {
            Directory.CreateDirectory(SpareListRepository.DbFolder);
            using (var conn = Open())
            {
                using (var cmd = new SQLiteCommand(string.Format(CreateTableSql, table), conn))
                {
                    cmd.ExecuteNonQuery();
                }
                AddMissingColumns(conn);
                ImportFromOldFiles(conn);
            }
        }

        // Tables made before the Pincode field or the mill address existed get the new columns
        // (existing records keep them empty; their address stays the office address).
        private static readonly string[] AddedColumns =
        {
            "Pincode", "MillAddressLine1", "MillAddressLine2", "MillDistrict", "MillState", "MillCountry", "MillPincode"
        };

        private void AddMissingColumns(SQLiteConnection conn)
        {
            foreach (var column in AddedColumns)
            {
                using (var check = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('" + table + "') WHERE name = '" + column + "';", conn))
                {
                    if (Convert.ToInt32(check.ExecuteScalar(), CultureInfo.InvariantCulture) > 0)
                    {
                        continue;
                    }
                }
                using (var alter = new SQLiteCommand("ALTER TABLE " + table + " ADD COLUMN " + column + " TEXT NOT NULL DEFAULT '';", conn))
                {
                    alter.ExecuteNonQuery();
                }
            }
        }

        // Earlier versions kept the contacts in Contacts.db or in Clients.db / Vendors.db / Suppliers.db.
        // When this table is still empty, the records are copied over once (keeping their IDs).
        private void ImportFromOldFiles(SQLiteConnection conn)
        {
            ImportFrom(conn, Path.Combine(SpareListRepository.DbFolder, PreviousContactsFile));
            ImportFrom(conn, Path.Combine(SpareListRepository.DbFolder, PartyKinds.LegacyFileName(kind)));
        }

        private void ImportFrom(SQLiteConnection conn, string oldPath)
        {
            if (!File.Exists(oldPath) || string.Equals(Path.GetFullPath(oldPath), Path.GetFullPath(dbPath), StringComparison.OrdinalIgnoreCase))
            {
                return;
            }
            using (var count = new SQLiteCommand("SELECT COUNT(*) FROM " + table + ";", conn))
            {
                if (Convert.ToInt32(count.ExecuteScalar(), CultureInfo.InvariantCulture) > 0)
                {
                    return;
                }
            }

            using (var attach = new SQLiteCommand("ATTACH DATABASE @Path AS old;", conn))
            {
                attach.Parameters.AddWithValue("@Path", oldPath);
                attach.ExecuteNonQuery();
            }
            try
            {
                // the very first version had no Pincode column
                bool hasPincode;
                using (var check = new SQLiteCommand("SELECT COUNT(*) FROM pragma_table_info('" + table + "', 'old') WHERE name = 'Pincode';", conn))
                {
                    hasPincode = Convert.ToInt32(check.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
                }
                var columns = "Id, Name, Phone, Email, AddressLine1, AddressLine2, District, State, Country, " +
                              (hasPincode ? "Pincode, " : "") + "GstNo, AdditionalInfo, CreatedOn, UpdatedOn";
                using (var copy = new SQLiteCommand(
                    "INSERT INTO main." + table + " (" + columns + ") SELECT " + columns + " FROM old." + table + ";", conn))
                {
                    copy.ExecuteNonQuery();
                }
            }
            catch (SQLiteException)
            {
                // the old file has no such table: nothing to bring over
            }
            finally
            {
                using (var detach = new SQLiteCommand("DETACH DATABASE old;", conn))
                {
                    detach.ExecuteNonQuery();
                }
            }
        }

        // ---- Create ----------------------------------------------------------

        // Saves a new record and returns its new Id (the code CL001 / V001 / S001 is built from it).
        public long Insert(Party party)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(string.Format(InsertSql, table), conn))
            {
                AddParameters(cmd, party);
                cmd.Parameters.AddWithValue("@Now", Now());
                return Convert.ToInt64(cmd.ExecuteScalar(), CultureInfo.InvariantCulture);
            }
        }

        // ---- Read ------------------------------------------------------------

        // Every record, in alphabetical order of the name.
        public List<Party> GetAll()
        {
            var result = new List<Party>();
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("SELECT * FROM " + table + " ORDER BY Name COLLATE NOCASE;", conn))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    result.Add(ReadParty(reader));
                }
            }
            return result;
        }

        // True if another record (not excludeId) already has this name.
        public bool NameExists(string name, long excludeId)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(
                "SELECT COUNT(*) FROM " + table + " WHERE Name = @Name COLLATE NOCASE AND Id <> @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Name", name.Trim());
                cmd.Parameters.AddWithValue("@Id", excludeId);
                return Convert.ToInt32(cmd.ExecuteScalar(), CultureInfo.InvariantCulture) > 0;
            }
        }

        // ---- Update ----------------------------------------------------------

        public void Update(Party party)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand(string.Format(UpdateSql, table), conn))
            {
                AddParameters(cmd, party);
                cmd.Parameters.AddWithValue("@Id", party.Id);
                cmd.Parameters.AddWithValue("@Now", Now());
                if (cmd.ExecuteNonQuery() == 0)
                {
                    throw new InvalidOperationException("This record no longer exists in the database.");
                }
            }
        }

        // ---- Delete ----------------------------------------------------------

        public bool Delete(long id)
        {
            using (var conn = Open())
            using (var cmd = new SQLiteCommand("DELETE FROM " + table + " WHERE Id = @Id;", conn))
            {
                cmd.Parameters.AddWithValue("@Id", id);
                return cmd.ExecuteNonQuery() > 0;
            }
        }

        // ---- Helpers ---------------------------------------------------------

        private SQLiteConnection Open()
        {
            var conn = new SQLiteConnection("Data Source=" + dbPath + ";Version=3;");
            conn.Open();
            return conn;
        }

        private static string Now()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }

        private static void AddParameters(SQLiteCommand cmd, Party p)
        {
            cmd.Parameters.AddWithValue("@Name", p.Name ?? "");
            cmd.Parameters.AddWithValue("@Phone", p.Phone ?? "");
            cmd.Parameters.AddWithValue("@Email", p.Email ?? "");
            cmd.Parameters.AddWithValue("@AddressLine1", p.AddressLine1 ?? "");
            cmd.Parameters.AddWithValue("@AddressLine2", p.AddressLine2 ?? "");
            cmd.Parameters.AddWithValue("@District", p.District ?? "");
            cmd.Parameters.AddWithValue("@State", p.State ?? "");
            cmd.Parameters.AddWithValue("@Country", p.Country ?? "");
            cmd.Parameters.AddWithValue("@Pincode", p.Pincode ?? "");
            cmd.Parameters.AddWithValue("@MillAddressLine1", p.MillAddressLine1 ?? "");
            cmd.Parameters.AddWithValue("@MillAddressLine2", p.MillAddressLine2 ?? "");
            cmd.Parameters.AddWithValue("@MillDistrict", p.MillDistrict ?? "");
            cmd.Parameters.AddWithValue("@MillState", p.MillState ?? "");
            cmd.Parameters.AddWithValue("@MillCountry", p.MillCountry ?? "");
            cmd.Parameters.AddWithValue("@MillPincode", p.MillPincode ?? "");
            cmd.Parameters.AddWithValue("@GstNo", p.GstNo ?? "");
            cmd.Parameters.AddWithValue("@AdditionalInfo", p.AdditionalInfo ?? "");
        }

        private Party ReadParty(SQLiteDataReader r)
        {
            return new Party
            {
                Id = r.GetInt64(r.GetOrdinal("Id")),
                Kind = kind,
                Name = r.GetString(r.GetOrdinal("Name")),
                Phone = r.GetString(r.GetOrdinal("Phone")),
                Email = r.GetString(r.GetOrdinal("Email")),
                AddressLine1 = r.GetString(r.GetOrdinal("AddressLine1")),
                AddressLine2 = r.GetString(r.GetOrdinal("AddressLine2")),
                District = r.GetString(r.GetOrdinal("District")),
                State = r.GetString(r.GetOrdinal("State")),
                Country = r.GetString(r.GetOrdinal("Country")),
                Pincode = r.GetString(r.GetOrdinal("Pincode")),
                MillAddressLine1 = r.GetString(r.GetOrdinal("MillAddressLine1")),
                MillAddressLine2 = r.GetString(r.GetOrdinal("MillAddressLine2")),
                MillDistrict = r.GetString(r.GetOrdinal("MillDistrict")),
                MillState = r.GetString(r.GetOrdinal("MillState")),
                MillCountry = r.GetString(r.GetOrdinal("MillCountry")),
                MillPincode = r.GetString(r.GetOrdinal("MillPincode")),
                GstNo = r.GetString(r.GetOrdinal("GstNo")),
                AdditionalInfo = r.GetString(r.GetOrdinal("AdditionalInfo"))
            };
        }
    }
}