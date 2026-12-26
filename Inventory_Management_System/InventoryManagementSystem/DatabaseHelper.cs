using System;
using System.Data;
using System.Data.OleDb;
using System.IO;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;

namespace InventoryManagementSystem
{
    // All Access connections and SQL statements are kept here.
    public static class DatabaseHelper
    {
        private static string connectionString;
        public static string DatabasePath
        {
            get
            {
                // The packaged executables use one common database, via a relative path.
                string local = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data", "Inventory.accdb");
                if (File.Exists(local)) return local;
                return Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "InventoryManagementSystem", "Data", "Inventory.accdb"));
            }
        }

        public static void Initialize()
        {
            if (!File.Exists(DatabasePath))
                throw new FileNotFoundException("Inventory.accdb is missing. Extract the complete ZIP first.", DatabasePath);
            Exception last = null;
            foreach (string provider in new[] { "Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0" })
            {
                try
                {
                    var b = new OleDbConnectionStringBuilder { Provider = provider, DataSource = DatabasePath };
                    using (var connection = new OleDbConnection(b.ConnectionString)) connection.Open();
                    connectionString = b.ConnectionString;
                    return;
                }
                catch (Exception ex) { last = ex; }
            }
            throw new InvalidOperationException("Could not open Microsoft Access. Install Microsoft 365 Access Runtime or ACE matching this application's x86/x64 architecture.\n" + last.Message);
        }

        private static OleDbConnection OpenConnection()
        {
            var c = new OleDbConnection(connectionString);
            try { c.Open(); return c; } catch { c.Dispose(); throw; }
        }

        private static OleDbParameter Text(string value)
        { return new OleDbParameter { OleDbType = OleDbType.VarWChar, Value = value }; }

        private static DataTable Select(string sql, params OleDbParameter[] parameters)
        {
            using (var c = OpenConnection())
            using (var cmd = new OleDbCommand(sql, c))
            using (var adapter = new OleDbDataAdapter(cmd))
            {
                cmd.Parameters.AddRange(parameters);
                var table = new DataTable(); adapter.Fill(table); return table;
            }
        }

        private static int Execute(string sql, params OleDbParameter[] parameters)
        {
            using (var c = OpenConnection())
            using (var cmd = new OleDbCommand(sql, c))
            {
                // ACE binds parameters by position, not by parameter name.
                cmd.Parameters.AddRange(parameters);
                return cmd.ExecuteNonQuery();
            }
        }
        private static string Hash(string password)
        {
            using (var sha = SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(password))).Replace("-", "").ToLowerInvariant();
        }

        public static bool Authenticate(string username, string password)
        {
            return Select("SELECT [Username] FROM [Users] WHERE [Username]=? AND [PasswordHash]=?", Text(username), Text(Hash(password))).Rows.Count > 0;
        }

        public static DataTable GetProducts(string field, string query, string filter)
        {
            string sql = "SELECT [ProductCode], [ProductName], [Category], [Quantity], [PurchasePrice], [SalePrice], [AddedDate], [ExpiryDate], [Status] FROM [Products]";
            var conditions = new List<string>();
            var parameters = new List<OleDbParameter>();
            // Only these known column names are permitted; values are parameterized.
            if (!String.IsNullOrWhiteSpace(query))
            {
                if (field != "ProductCode" && field != "ProductName" && field != "Category") field = "ProductName";
                conditions.Add("InStr(1, [" + field + "], ?, 1) > 0");
                parameters.Add(Text(query.Trim()));
            }
            if (filter == "low")
            {
                conditions.Add("[Quantity] <= ?");
                parameters.Add(new OleDbParameter { OleDbType = OleDbType.Integer, Value = InventoryAlerts.LowStockLimit });
            }
            if (filter == "expiry")
            {
                conditions.Add("[ExpiryDate] IS NOT NULL AND [ExpiryDate] < ?");
                parameters.Add(new OleDbParameter { OleDbType = OleDbType.Date, Value = DateTime.Today.AddDays(InventoryAlerts.ExpiryWarningDays + 1) });
            }
            if (conditions.Count > 0) sql += " WHERE " + String.Join(" AND ", conditions);
            return Select(sql + " ORDER BY [ProductCode]", parameters.ToArray());
        }

        public static Product GetProduct(string code)
        {
            var t = Select("SELECT * FROM [Products] WHERE [ProductCode]=?", Text(code));
            if (t.Rows.Count == 0) return null;
            var r = t.Rows[0];
            return new Product {
                ProductCode = (string)r["ProductCode"], ProductName = (string)r["ProductName"], Category = (string)r["Category"],
                Quantity = Convert.ToInt32(r["Quantity"]), PurchasePrice = Convert.ToDecimal(r["PurchasePrice"]), SalePrice = Convert.ToDecimal(r["SalePrice"]),
                AddedDate = Convert.ToDateTime(r["AddedDate"]), ExpiryDate = r["ExpiryDate"] == DBNull.Value ? (DateTime?)null : Convert.ToDateTime(r["ExpiryDate"]),
                Status = (string)r["Status"]
            };
        }
        private static OleDbParameter[] Values(Product p)
        {
            return new[] { Text(p.ProductCode), Text(p.ProductName), Text(p.Category),
                new OleDbParameter { OleDbType = OleDbType.Integer, Value = p.Quantity },
                new OleDbParameter { OleDbType = OleDbType.Currency, Value = p.PurchasePrice },
                new OleDbParameter { OleDbType = OleDbType.Currency, Value = p.SalePrice },
                new OleDbParameter { OleDbType = OleDbType.Date, Value = p.AddedDate.Date },
                new OleDbParameter { OleDbType = OleDbType.Date, Value = p.ExpiryDate.HasValue ? (object)p.ExpiryDate.Value.Date : DBNull.Value },
                Text(p.Status) };
        }
        public static void InsertProduct(Product p)
        {
            Execute("INSERT INTO [Products] ([ProductCode],[ProductName],[Category],[Quantity],[PurchasePrice],[SalePrice],[AddedDate],[ExpiryDate],[Status]) VALUES (?,?,?,?,?,?,?,?,?)", Values(p));
        }
        public static void UpdateProduct(string originalCode, Product p)
        {
            var args = new List<OleDbParameter>(Values(p)); args.Add(Text(originalCode));
            if (Execute("UPDATE [Products] SET [ProductCode]=?,[ProductName]=?,[Category]=?,[Quantity]=?,[PurchasePrice]=?,[SalePrice]=?,[AddedDate]=?,[ExpiryDate]=?,[Status]=? WHERE [ProductCode]=?", args.ToArray()) != 1)
                throw new InvalidOperationException("Product no longer exists.");
        }
        public static void DeleteProduct(string code)
        {
            if (Execute("DELETE FROM [Products] WHERE [ProductCode]=?", Text(code)) != 1)
                throw new InvalidOperationException("Product no longer exists.");
        }
    }
}
