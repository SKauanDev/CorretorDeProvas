using Microsoft.Data.Sqlite;
using System;
using System.Collections.Generic;
using System.IO;

namespace CorretorDeProvas
{
    public static class Database
    {
        public static string GetDatabasePath()
        {
            string folderPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "CorretorDeProvas");

            // Se a pasta não existir, cria
            if (!Directory.Exists(folderPath))
            {
                Directory.CreateDirectory(folderPath);
            }

            return Path.Combine(folderPath, "corretor_de_provas.db");
        }

        private static readonly string DbPath = GetDatabasePath(); // ✅ Corrigido para usar o caminho correto

        public static void Initialize()
        {
            using (var connection = new SqliteConnection($"Data Source={DbPath}"))
            {
                connection.Open();
                string tableGabarito = @"CREATE TABLE IF NOT EXISTS Gabarito (
                                        Questao INTEGER PRIMARY KEY,
                                        Resposta TEXT NOT NULL
                                    );";

                string tableAlunos = @"CREATE TABLE IF NOT EXISTS Alunos (
                                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                                        Nome TEXT NOT NULL
                                    );";

                string tableRespostas = @"CREATE TABLE IF NOT EXISTS Respostas (
                                        Id INTEGER PRIMARY KEY AUTOINCREMENT,
                                        AlunoId INTEGER NOT NULL,
                                        Questao INTEGER NOT NULL,
                                        Resposta TEXT NOT NULL,
                                        FOREIGN KEY (AlunoId) REFERENCES Alunos(Id)
                                    );";

                using (var command = connection.CreateCommand())
                {
                    command.CommandText = tableGabarito;
                    command.ExecuteNonQuery();

                    command.CommandText = tableAlunos;
                    command.ExecuteNonQuery();

                    command.CommandText = tableRespostas;
                    command.ExecuteNonQuery();
                }
            }
        }

        public static void SalvarGabarito(Dictionary<int, string> gabarito)
        {
            using (var connection = new SqliteConnection($"Data Source={DbPath}"))
            {
                connection.Open();

                using (var command = connection.CreateCommand())
                {
                    // Apaga todos os dados antigos do gabarito
                    command.CommandText = "DELETE FROM Gabarito;";
                    command.ExecuteNonQuery();
                }

                // Insere os novos dados
                foreach (var item in gabarito)
                {
                    using (var command = connection.CreateCommand())
                    {
                        command.CommandText = "INSERT INTO Gabarito (Questao, Resposta) VALUES (@Questao, @Resposta)";
                        command.Parameters.AddWithValue("@Questao", item.Key);
                        command.Parameters.AddWithValue("@Resposta", item.Value);
                        command.ExecuteNonQuery();
                    }
                }
            }
        }

        public static Dictionary<int, string> CarregarGabarito()
        {
            var gabarito = new Dictionary<int, string>();

            try
            {
                using (var connection = new SqliteConnection($"Data Source={DbPath}"))
                {
                    connection.Open();
                    using (var command = connection.CreateCommand())
                    {
                        command.CommandText = "SELECT Questao, Resposta FROM Gabarito";
                        using (var reader = command.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                gabarito[reader.GetInt32(0)] = reader.GetString(1);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                
            }

            return gabarito;
        }
    }
}
