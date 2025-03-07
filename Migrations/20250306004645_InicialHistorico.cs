using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CorretorDeProvas.Migrations
{
    /// <inheritdoc />
    public partial class InicialHistorico : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "HistoricoCorrecoes",
                columns: table => new
                {
                    Id = table.Column<int>(type: "INTEGER", nullable: false)
                        .Annotation("Sqlite:Autoincrement", true),
                    AlunoId = table.Column<int>(type: "INTEGER", nullable: false),
                    Aluno = table.Column<string>(type: "TEXT", nullable: false),
                    NumeroQuestao = table.Column<int>(type: "INTEGER", nullable: false),
                    RespostaDada = table.Column<string>(type: "TEXT", nullable: false),
                    Acertou = table.Column<bool>(type: "INTEGER", nullable: false),
                    NotaRecebida = table.Column<double>(type: "REAL", nullable: false),
                    DataCorrecao = table.Column<DateTime>(type: "TEXT", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_HistoricoCorrecoes", x => x.Id);
                });
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "HistoricoCorrecoes");
        }
    }
}
