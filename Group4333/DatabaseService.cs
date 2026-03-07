using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using Microsoft.Data.SqlClient;

namespace Group4333
{
    public class ClientData
    {
        public int Id { get; set; }
        public int ClientCode { get; set; }
        public string Position { get; set; }
        public string Login { get; set; }
        public string LoginType { get; set; }
    }

    public static class DatabaseService
    {
        private static string GetConnectionString()
        {
            return ConfigurationManager.ConnectionStrings["Lab3Connection"].ConnectionString;
        }
        public static void EnsureTableExists()
        {
            using (var conn = new SqlConnection(GetConnectionString()))
            {
                conn.Open();
                string sql = @"
                    IF NOT EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[Clients]') AND type in (N'U'))
                    CREATE TABLE [dbo].[Clients] (
                        [Id] INT IDENTITY(1,1) PRIMARY KEY,
                        [ClientCode] INT,
                        [Position] NVARCHAR(100),
                        [Login] NVARCHAR(100),
                        [LoginType] NVARCHAR(50)
                    )";
                using (var cmd = new SqlCommand(sql, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }
        public static void SaveClient(ClientData client)
        {
            using (var conn = new SqlConnection(GetConnectionString()))
            {
                conn.Open();
                string sql = @"INSERT INTO Clients (ClientCode, Position, Login, LoginType) 
                           VALUES (@ClientCode, @Position, @Login, @LoginType)";
                using (var cmd = new SqlCommand(sql, conn))
                {
                    cmd.Parameters.AddWithValue("@ClientCode", client.ClientCode);
                    cmd.Parameters.AddWithValue("@Position", client.Position ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@Login", client.Login ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@LoginType", client.LoginType ?? (object)DBNull.Value);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        public static List<ClientData> GetAllClients()
        {
            var clients = new List<ClientData>();
            using (var conn = new SqlConnection(GetConnectionString()))
            {
                conn.Open();
                string sql = "SELECT Id, ClientCode, Position, Login, LoginType FROM Clients";
                using (var cmd = new SqlCommand(sql, conn))
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        clients.Add(new ClientData
                        {
                            Id = reader.GetInt32(0),
                            ClientCode = reader.GetInt32(1),
                            Position = reader.GetString(2),
                            Login = reader.GetString(3),
                            LoginType = reader.GetString(4)
                        });
                    }
                }
            }
            return clients;
        }
    }
}
