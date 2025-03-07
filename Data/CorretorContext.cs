using CorretorDeProvas;
using Microsoft.EntityFrameworkCore;
using System.Collections.Generic;

namespace CorretorDeProvas.Data
{
    public class CorretorContext : DbContext
    {
        public DbSet<Gabarito> Gabaritos { get; set; }
        public DbSet<Aluno> Alunos { get; set; }
        public DbSet<RespostaAluno> RespostasAlunos { get; set; }
        public DbSet<Resultado> Resultados { get; set; }

        protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        {
            optionsBuilder.UseSqlite($"Data Source={CorretorDeProvas.Database.GetDatabasePath()}");
        }
    }

    public class Gabarito
    {
        public int Id { get; set; }
        public int NumeroQuestao { get; set; }
        public string RespostaCorreta { get; set; }
    }

    public class Aluno
    {
        public int Id { get; set; }
        public string Nome { get; set; }
        public List<RespostaAluno> Respostas { get; set; }
    }

    public class RespostaAluno
    {
        public int Id { get; set; }
        public int AlunoId { get; set; }
        public Aluno Aluno { get; set; }
        public int NumeroQuestao { get; set; }
        public string RespostaDada { get; set; }
    }

    public class Resultado
    {
        public int Id { get; set; }
        public int AlunoId { get; set; }
        public Aluno Aluno { get; set; }
        public double Nota { get; set; }
    }
}
