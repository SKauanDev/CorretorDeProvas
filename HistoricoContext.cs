using CorretorDeProvas;
using Microsoft.EntityFrameworkCore;
using System;

namespace CorretorDeProvas
{

    public class HistoricoContext : DbContext
    {
        public DbSet<HistoricoCorrecao> HistoricoCorrecoes { get; set; }

        public HistoricoContext()
        {
            Database.EnsureCreated(); // Garante que o banco e as tabelas sejam criadas se não existirem
        }

        protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        {
            optionsBuilder.UseSqlite($"Data Source=historico.db");// Novo banco de dados
        }
    }

    public class HistoricoCorrecao
    {
        public int Id { get; set; }
        public int AlunoId { get; set; }
        public string Aluno { get; set; }
        public int NumeroQuestao { get; set; }
        public string RespostaDada { get; set; }
        public bool Acertou { get; set; }
        public double NotaRecebida { get; set; }
        public DateTime DataCorrecao { get; set; } = DateTime.Now;
    }

}
