using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.Data.Odbc;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FinTrackWebApp.Models;
using Microsoft.Data.SqlClient;

namespace FinTrackWebApp.Services
{
    [SupportedOSPlatform("windows")]
    public class FinTrackDbService
    {
        private readonly string _sqlConnStr;
        private readonly string _oleDbConnStr;

        public string OleDbFilePath { get; }

        public FinTrackDbService(string contentRootPath)
        {
            string dbFolder = Path.Combine(contentRootPath, "Databases");
            Directory.CreateDirectory(dbFolder);

            OleDbFilePath = Path.Combine(dbFolder, "FinTrack_OleDb.accdb");

            _sqlConnStr = "Server=.\\SQLEXPRESS;Integrated Security=true;TrustServerCertificate=True;";
            _oleDbConnStr = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={OleDbFilePath};";

            EnsureAccessFile(OleDbFilePath);
        }

        private static string BuildMySqlOdbcConnStr(bool includeDatabase)
        {
            string dbPart = includeDatabase ? "Database=fintrack_db;" : string.Empty;
            return $"Driver={{MySQL ODBC 26.10 Unicode Driver}};Server=localhost;Port=3306;{dbPart}Uid=root;Pwd=root;";
        }

        private static void EnsureAccessFile(string path)
        {
            if (File.Exists(path) && new FileInfo(path).Length > 0) return;
            if (File.Exists(path)) File.Delete(path);

            Type? adoxType = Type.GetTypeFromProgID("ADOX.Catalog");
            if (adoxType == null)
                throw new InvalidOperationException("Microsoft Access Database Engine (ADOX) is not available.");

            dynamic catalog = Activator.CreateInstance(adoxType)!;
            try
            {
                catalog.Create($"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={path}");
            }
            finally
            {
                Marshal.ReleaseComObject(catalog);
            }
        }

        // ── Schema Initialization ─────────────────────────────────────────
        private void EnsureSqlSchema()
        {
            var masterBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "master" };
            using (var masterConn = new SqlConnection(masterBuilder.ConnectionString))
            {
                masterConn.Open();
                using var cmdDb = masterConn.CreateCommand();
                cmdDb.CommandText = "IF DB_ID('FinTrackDb') IS NULL CREATE DATABASE FinTrackDb;";
                cmdDb.ExecuteNonQuery();
            }

            var dbBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
            using var conn = new SqlConnection(dbBuilder.ConnectionString);
            conn.Open();
            using var cmdTable = conn.CreateCommand();
            cmdTable.CommandText = @"IF OBJECT_ID('dbo.Expenses', 'U') IS NULL
                CREATE TABLE dbo.Expenses (
                    ExpenseID   INT IDENTITY(1,1) PRIMARY KEY,
                    Title       NVARCHAR(150) NOT NULL,
                    Category    NVARCHAR(50)  NOT NULL,
                    Amount      DECIMAL(12,2) NOT NULL,
                    ExpenseDate VARCHAR(20)   NOT NULL,
                    Notes       NVARCHAR(300) NULL
                );";
            cmdTable.ExecuteNonQuery();
        }

        private void EnsureOleDbSchema()
        {
            EnsureAccessFile(OleDbFilePath);
            using var conn = new OleDbConnection(_oleDbConnStr);
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "CREATE TABLE Expenses (ExpenseID AUTOINCREMENT PRIMARY KEY, Title TEXT(150) NOT NULL, Category TEXT(50) NOT NULL, Amount DOUBLE NOT NULL, ExpenseDate TEXT(20) NOT NULL, Notes TEXT(255));";
            try { cmd.ExecuteNonQuery(); } catch { /* Already exists */ }
        }

        private static void EnsureMySqlSchema()
        {
            using (var serverConn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: false)))
            {
                serverConn.Open();
                using var cmdDb = serverConn.CreateCommand();
                cmdDb.CommandText = "CREATE DATABASE IF NOT EXISTS fintrack_db;";
                cmdDb.ExecuteNonQuery();
            }

            using var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true));
            conn.Open();
            using var cmdTable = conn.CreateCommand();
            cmdTable.CommandText = @"CREATE TABLE IF NOT EXISTS Expenses (
                ExpenseID   INT AUTO_INCREMENT PRIMARY KEY,
                Title       VARCHAR(150) NOT NULL,
                Category    VARCHAR(50)  NOT NULL,
                Amount      DECIMAL(12,2) NOT NULL,
                ExpenseDate VARCHAR(20)  NOT NULL,
                Notes       VARCHAR(300) NULL
            );";
            cmdTable.ExecuteNonQuery();
        }

        private static readonly CreateExpenseRequest[] IndianSeedExpenses =
        {
            new() { Title = "Team Lunch at Udupi Darshini", Category = "Food", Amount = 1450.00m, Date = "2026-12-08", Notes = "Client catch-up lunch and filter coffee" },
            new() { Title = "Swiggy Late-Night Biryani Order", Category = "Food", Amount = 485.00m, Date = "2026-12-06", Notes = "Dinner during sprint release" },
            new() { Title = "Metro Smart Card Recharge", Category = "Travel", Amount = 500.00m, Date = "2026-12-09", Notes = "Monthly commute top-up via UPI" },
            new() { Title = "Uber Auto to Tech Park", Category = "Travel", Amount = 240.00m, Date = "2026-12-05", Notes = "Morning office commute" },
            new() { Title = "JioFiber Broadband Plan", Category = "Bills", Amount = 1178.00m, Date = "2026-12-03", Notes = "300 Mbps monthly internet bill" },
            new() { Title = "BESCOM Electricity Bill", Category = "Bills", Amount = 2340.00m, Date = "2026-12-01", Notes = "Monthly power bill paid via BHIM UPI" },
            new() { Title = "Myntra Festive Kurta Set", Category = "Shopping", Amount = 1899.00m, Date = "2026-12-04", Notes = "Ethnic wear for office event" },
            new() { Title = "BigBasket Weekly Groceries", Category = "Shopping", Amount = 1620.00m, Date = "2026-12-02", Notes = "Dal, rice, spices, and fresh produce" },
            new() { Title = "Apollo Pharmacy Essentials", Category = "Health", Amount = 680.00m, Date = "2026-12-07", Notes = "Multivitamins and first-aid kit" },
            new() { Title = "Annual Preventive Health Checkup", Category = "Health", Amount = 2499.00m, Date = "2026-11-28", Notes = "Full body diagnostic lab panel" },
            new() { Title = "UPI Family Wedding Shagun", Category = "Other", Amount = 1100.00m, Date = "2026-11-30", Notes = "Gift transfer for cousin's wedding" },
            new() { Title = "Laptop Stand & USB-C Hub", Category = "Other", Amount = 1350.00m, Date = "2026-11-26", Notes = "Desk ergonomics accessory" }
        };

        private void SeedIfEmpty(string ledgerKey)
        {
            switch (ledgerKey)
            {
                case "corporate":
                    var sqlBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
                    using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                    {
                        conn.Open();
                        using var countCmd = conn.CreateCommand();
                        countCmd.CommandText = "SELECT COUNT(*) FROM dbo.Expenses;";
                        if (Convert.ToInt32(countCmd.ExecuteScalar()) == 0)
                        {
                            foreach (var item in IndianSeedExpenses)
                            {
                                using var ins = conn.CreateCommand();
                                ins.CommandText = "INSERT INTO dbo.Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (@t, @c, @a, @d, @n);";
                                ins.Parameters.AddWithValue("@t", item.Title);
                                ins.Parameters.AddWithValue("@c", item.Category);
                                ins.Parameters.AddWithValue("@a", item.Amount);
                                ins.Parameters.AddWithValue("@d", item.Date);
                                ins.Parameters.AddWithValue("@n", item.Notes);
                                ins.ExecuteNonQuery();
                            }
                        }
                    }
                    break;

                case "petty_cash":
                    using (var conn = new OleDbConnection(_oleDbConnStr))
                    {
                        conn.Open();
                        using var countCmd = conn.CreateCommand();
                        countCmd.CommandText = "SELECT COUNT(*) FROM Expenses;";
                        if (Convert.ToInt32(countCmd.ExecuteScalar()) == 0)
                        {
                            foreach (var item in IndianSeedExpenses)
                            {
                                using var ins = conn.CreateCommand();
                                ins.CommandText = "INSERT INTO Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (?, ?, ?, ?, ?);";
                                ins.Parameters.AddWithValue("@p1", item.Title);
                                ins.Parameters.AddWithValue("@p2", item.Category);
                                ins.Parameters.AddWithValue("@p3", Convert.ToDouble(item.Amount));
                                ins.Parameters.AddWithValue("@p4", item.Date);
                                ins.Parameters.AddWithValue("@p5", item.Notes);
                                ins.ExecuteNonQuery();
                            }
                        }
                    }
                    break;

                case "cloud_wallet":
                    using (var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true)))
                    {
                        conn.Open();
                        using var countCmd = conn.CreateCommand();
                        countCmd.CommandText = "SELECT COUNT(*) FROM Expenses;";
                        if (Convert.ToInt32(countCmd.ExecuteScalar()) == 0)
                        {
                            foreach (var item in IndianSeedExpenses)
                            {
                                using var ins = conn.CreateCommand();
                                ins.CommandText = "INSERT INTO Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (?, ?, ?, ?, ?);";
                                ins.Parameters.AddWithValue("@p1", item.Title);
                                ins.Parameters.AddWithValue("@p2", item.Category);
                                ins.Parameters.AddWithValue("@p3", item.Amount);
                                ins.Parameters.AddWithValue("@p4", item.Date);
                                ins.Parameters.AddWithValue("@p5", item.Notes);
                                ins.ExecuteNonQuery();
                            }
                        }
                    }
                    break;
            }
        }

        // ── READ ALL 3 LEDGERS ────────────────────────────────────────────
        public Dictionary<string, List<ExpenseDto>> GetAllLedgers()
        {
            return new Dictionary<string, List<ExpenseDto>>
            {
                ["corporate"] = GetExpenses("corporate"),
                ["petty_cash"] = GetExpenses("petty_cash"),
                ["cloud_wallet"] = GetExpenses("cloud_wallet")
            };
        }

        public List<ExpenseDto> GetExpenses(string ledgerKey)
        {
            var table = new DataTable();
            switch (ledgerKey)
            {
                case "corporate":
                    EnsureSqlSchema();
                    SeedIfEmpty("corporate");
                    var sqlBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
                    using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                    using (var adapter = new SqlDataAdapter("SELECT ExpenseID, Title, Category, Amount, ExpenseDate, Notes FROM dbo.Expenses ORDER BY ExpenseID DESC;", conn))
                    {
                        adapter.Fill(table);
                    }
                    break;

                case "petty_cash":
                    EnsureOleDbSchema();
                    SeedIfEmpty("petty_cash");
                    using (var conn = new OleDbConnection(_oleDbConnStr))
                    using (var adapter = new OleDbDataAdapter("SELECT ExpenseID, Title, Category, Amount, ExpenseDate, Notes FROM Expenses ORDER BY ExpenseID DESC;", conn))
                    {
                        adapter.Fill(table);
                    }
                    break;

                case "cloud_wallet":
                    EnsureMySqlSchema();
                    SeedIfEmpty("cloud_wallet");
                    using (var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true)))
                    using (var adapter = new OdbcDataAdapter("SELECT ExpenseID, Title, Category, Amount, ExpenseDate, Notes FROM Expenses ORDER BY ExpenseID DESC;", conn))
                    {
                        adapter.Fill(table);
                    }
                    break;

                default:
                    throw new ArgumentException($"Unknown ledger key: {ledgerKey}");
            }

            var list = new List<ExpenseDto>();
            foreach (DataRow row in table.Rows)
            {
                list.Add(new ExpenseDto
                {
                    Id = row["ExpenseID"]?.ToString() ?? string.Empty,
                    Title = row["Title"]?.ToString() ?? string.Empty,
                    Category = row["Category"]?.ToString() ?? "Other",
                    Amount = Convert.ToDecimal(row["Amount"]),
                    Date = row["ExpenseDate"]?.ToString() ?? string.Empty,
                    Notes = row["Notes"] == DBNull.Value ? string.Empty : (row["Notes"]?.ToString() ?? string.Empty)
                });
            }
            return list;
        }

        // ── CREATE ────────────────────────────────────────────────────────
        public string InsertExpense(string ledgerKey, CreateExpenseRequest req)
        {
            string notes = req.Notes ?? string.Empty;
            switch (ledgerKey)
            {
                case "corporate":
                    EnsureSqlSchema();
                    SeedIfEmpty("corporate");
                    var sqlBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
                    using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "INSERT INTO dbo.Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (@t, @c, @a, @d, @n); SELECT SCOPE_IDENTITY();";
                        cmd.Parameters.AddWithValue("@t", req.Title);
                        cmd.Parameters.AddWithValue("@c", req.Category);
                        cmd.Parameters.AddWithValue("@a", req.Amount);
                        cmd.Parameters.AddWithValue("@d", req.Date);
                        cmd.Parameters.AddWithValue("@n", notes);
                        return cmd.ExecuteScalar()?.ToString() ?? "0";
                    }

                case "petty_cash":
                    EnsureOleDbSchema();
                    SeedIfEmpty("petty_cash");
                    using (var conn = new OleDbConnection(_oleDbConnStr))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "INSERT INTO Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (?, ?, ?, ?, ?);";
                        cmd.Parameters.AddWithValue("@p1", req.Title);
                        cmd.Parameters.AddWithValue("@p2", req.Category);
                        cmd.Parameters.AddWithValue("@p3", Convert.ToDouble(req.Amount));
                        cmd.Parameters.AddWithValue("@p4", req.Date);
                        cmd.Parameters.AddWithValue("@p5", notes);
                        cmd.ExecuteNonQuery();

                        using var idCmd = conn.CreateCommand();
                        idCmd.CommandText = "SELECT @@IDENTITY;";
                        return idCmd.ExecuteScalar()?.ToString() ?? "0";
                    }

                case "cloud_wallet":
                    EnsureMySqlSchema();
                    SeedIfEmpty("cloud_wallet");
                    using (var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true)))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "INSERT INTO Expenses (Title, Category, Amount, ExpenseDate, Notes) VALUES (?, ?, ?, ?, ?);";
                        cmd.Parameters.AddWithValue("@p1", req.Title);
                        cmd.Parameters.AddWithValue("@p2", req.Category);
                        cmd.Parameters.AddWithValue("@p3", req.Amount);
                        cmd.Parameters.AddWithValue("@p4", req.Date);
                        cmd.Parameters.AddWithValue("@p5", notes);
                        cmd.ExecuteNonQuery();

                        using var idCmd = conn.CreateCommand();
                        idCmd.CommandText = "SELECT LAST_INSERT_ID();";
                        return idCmd.ExecuteScalar()?.ToString() ?? "0";
                    }

                default:
                    throw new ArgumentException($"Unknown ledger key: {ledgerKey}");
            }
        }

        // ── UPDATE ────────────────────────────────────────────────────────
        public void UpdateExpense(string ledgerKey, int id, ExpenseDto req)
        {
            string notes = req.Notes ?? string.Empty;
            switch (ledgerKey)
            {
                case "corporate":
                    EnsureSqlSchema();
                    SeedIfEmpty("corporate");
                    var sqlBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
                    using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "UPDATE dbo.Expenses SET Title = @t, Category = @c, Amount = @a, ExpenseDate = @d, Notes = @n WHERE ExpenseID = @id;";
                        cmd.Parameters.AddWithValue("@t", req.Title);
                        cmd.Parameters.AddWithValue("@c", req.Category);
                        cmd.Parameters.AddWithValue("@a", req.Amount);
                        cmd.Parameters.AddWithValue("@d", req.Date);
                        cmd.Parameters.AddWithValue("@n", notes);
                        cmd.Parameters.AddWithValue("@id", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                case "petty_cash":
                    EnsureOleDbSchema();
                    SeedIfEmpty("petty_cash");
                    using (var conn = new OleDbConnection(_oleDbConnStr))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "UPDATE Expenses SET Title = ?, Category = ?, Amount = ?, ExpenseDate = ?, Notes = ? WHERE ExpenseID = ?;";
                        cmd.Parameters.AddWithValue("@p1", req.Title);
                        cmd.Parameters.AddWithValue("@p2", req.Category);
                        cmd.Parameters.AddWithValue("@p3", Convert.ToDouble(req.Amount));
                        cmd.Parameters.AddWithValue("@p4", req.Date);
                        cmd.Parameters.AddWithValue("@p5", notes);
                        cmd.Parameters.AddWithValue("@p6", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                case "cloud_wallet":
                    EnsureMySqlSchema();
                    SeedIfEmpty("cloud_wallet");
                    using (var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true)))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "UPDATE Expenses SET Title = ?, Category = ?, Amount = ?, ExpenseDate = ?, Notes = ? WHERE ExpenseID = ?;";
                        cmd.Parameters.AddWithValue("@p1", req.Title);
                        cmd.Parameters.AddWithValue("@p2", req.Category);
                        cmd.Parameters.AddWithValue("@p3", req.Amount);
                        cmd.Parameters.AddWithValue("@p4", req.Date);
                        cmd.Parameters.AddWithValue("@p5", notes);
                        cmd.Parameters.AddWithValue("@p6", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                default:
                    throw new ArgumentException($"Unknown ledger key: {ledgerKey}");
            }
        }

        // ── DELETE ────────────────────────────────────────────────────────
        public void DeleteExpense(string ledgerKey, int id)
        {
            switch (ledgerKey)
            {
                case "corporate":
                    EnsureSqlSchema();
                    SeedIfEmpty("corporate");
                    var sqlBuilder = new SqlConnectionStringBuilder(_sqlConnStr) { InitialCatalog = "FinTrackDb" };
                    using (var conn = new SqlConnection(sqlBuilder.ConnectionString))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "DELETE FROM dbo.Expenses WHERE ExpenseID = @id;";
                        cmd.Parameters.AddWithValue("@id", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                case "petty_cash":
                    EnsureOleDbSchema();
                    SeedIfEmpty("petty_cash");
                    using (var conn = new OleDbConnection(_oleDbConnStr))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "DELETE FROM Expenses WHERE ExpenseID = ?;";
                        cmd.Parameters.AddWithValue("@p1", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                case "cloud_wallet":
                    EnsureMySqlSchema();
                    SeedIfEmpty("cloud_wallet");
                    using (var conn = new OdbcConnection(BuildMySqlOdbcConnStr(includeDatabase: true)))
                    {
                        conn.Open();
                        using var cmd = conn.CreateCommand();
                        cmd.CommandText = "DELETE FROM Expenses WHERE ExpenseID = ?;";
                        cmd.Parameters.AddWithValue("@p1", id);
                        cmd.ExecuteNonQuery();
                    }
                    break;

                default:
                    throw new ArgumentException($"Unknown ledger key: {ledgerKey}");
            }
        }
    }
}
