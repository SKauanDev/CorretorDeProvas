using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using Microsoft.Win32;
using CorretorDeProvas.Data;
using Microsoft.EntityFrameworkCore;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.IO;
using System.Windows.Controls;
using System.Windows.Media;
using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.Sqlite;

namespace CorretorDeProvas
{
    public partial class MainWindow : Window
    {
        private CorretorContext dbContext = new CorretorContext();
        private double valorTotalProva = 100;
        private Dictionary<int, double> valoresQuestoes = new Dictionary<int, double>();
        private readonly HistoricoContext historicoDbContext;


        public MainWindow()
        {
            InitializeComponent();
            dbContext.Database.EnsureCreated();
            CarregarGabarito();
            CarregarAlunos();
            LimparDadosAoIniciar();
            historicoDbContext = new HistoricoContext();
            CarregarHistoricoCorrecoes();
        }

        // Limpa os dados ao iniciar o programa
        private void LimparDadosAoIniciar()
        {
            using (var dbContext = new CorretorContext())
            {
                dbContext.RespostasAlunos.RemoveRange(dbContext.RespostasAlunos);
                dbContext.Alunos.RemoveRange(dbContext.Alunos);
                dbContext.SaveChanges();
            }

            // Recarrega o gabarito após limpar os dados
            var gabaritoAtual = Database.CarregarGabarito();
        }

        // Adicionar questão ao gabarito
        private void BtnAdicionarQuestao_Click(object sender, RoutedEventArgs e)
        {
            if (int.TryParse(txtNumeroQuestao.Text, out int numeroQuestao) &&
                !string.IsNullOrWhiteSpace(txtResposta.Text))
            {
                string resposta = txtResposta.Text.Trim().ToUpper();
                if (!dbContext.Gabaritos.Any(q => q.NumeroQuestao == numeroQuestao))
                {
                    dbContext.Gabaritos.Add(new Gabarito { NumeroQuestao = numeroQuestao, RespostaCorreta = resposta });
                    dbContext.SaveChanges();
                    CarregarGabarito();
                    txtNumeroQuestao.Clear();
                    txtResposta.Clear();
                }
                else
                {
                    MessageBox.Show("Essa questão já foi adicionada!", "Aviso", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
            else
            {
                MessageBox.Show("Preencha corretamente o número da questão e a resposta!", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Remover questão do gabarito
        private void BtnRemoverQuestao_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.Tag is int numeroQuestao)
            {
                var questao = dbContext.Gabaritos.FirstOrDefault(q => q.NumeroQuestao == numeroQuestao);
                if (questao != null)
                {
                    dbContext.Gabaritos.Remove(questao);
                    dbContext.SaveChanges();
                    CarregarGabarito();
                }
            }
        }

        // Carregar gabarito na ListView
        private void CarregarGabarito()
        {
            lstGabarito.ItemsSource = dbContext.Gabaritos.ToList();
        }

        // Importar respostas dos alunos via Excel
        private void BtnImportar_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Arquivos Excel (*.xlsx)|*.xlsx"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                ImportarPlanilha(openFileDialog.FileName);
                MessageBox.Show("Respostas importadas com sucesso!", "Importação", MessageBoxButton.OK, MessageBoxImage.Information);
                CarregarAlunos();
            }
        }

        private void ImportarPlanilha(string filePath)
        {
            using (var dbContext = new CorretorContext())
            {

                if (dbContext.Gabaritos.Any() || dbContext.Alunos.Any() || dbContext.RespostasAlunos.Any())
                {
                    LimparDadosAoIniciar();
                }

                Database.CarregarGabarito();
            }

            ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
            using (ExcelPackage package = new ExcelPackage(new FileInfo(filePath)))
            {
                ExcelWorksheet sheet = package.Workbook.Worksheets[0];
                int colCount = sheet.Dimension.End.Column;
                int rowCount = sheet.Dimension.End.Row;

                for (int row = 2; row <= rowCount; row++)
                {
                    string nomeAluno = sheet.Cells[row, 1].Text.Trim();
                    if (string.IsNullOrWhiteSpace(nomeAluno)) continue;

                    var aluno = dbContext.Alunos.Include(a => a.Respostas).FirstOrDefault(a => a.Nome == nomeAluno);
                    if (aluno == null)
                    {
                        aluno = new Aluno { Nome = nomeAluno, Respostas = new List<RespostaAluno>() };
                        dbContext.Alunos.Add(aluno);
                    }

                    for (int col = 2; col <= colCount; col++)
                    {
                        int numeroQuestao = col - 1;
                        string respostaDada = sheet.Cells[row, col].Text.Trim();

                        if (!string.IsNullOrWhiteSpace(respostaDada))
                        {
                            if (aluno.Respostas == null)
                            {
                                aluno.Respostas = new List<RespostaAluno>();
                            }

                            if (!aluno.Respostas.Any(r => r.NumeroQuestao == numeroQuestao))
                            {
                                aluno.Respostas.Add(new RespostaAluno { NumeroQuestao = numeroQuestao, RespostaDada = respostaDada });
                            }
                        }
                    }
                }

                dbContext.SaveChanges();
                MessageBox.Show("Importação concluída com sucesso!", "Sucesso", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }


        private void CarregarAlunos()
        {
            lstAlunos.ItemsSource = dbContext.Alunos.ToList();
        }

        // Corrigir provas e exibir resultados
        private void BtnCorrigir_Click(object sender, RoutedEventArgs e)
        {
            if (!double.TryParse(txtValorTotalProva.Text, out valorTotalProva) || valorTotalProva <= 0)
            {
                MessageBox.Show("Insira um valor válido para a prova!", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            var gabarito = dbContext.Gabaritos.ToList();
            var alunos = dbContext.Alunos.Include(a => a.Respostas).ToList();

            if (gabarito.Count == 0)
            {
                MessageBox.Show("O gabarito está vazio! Adicione questões antes de corrigir.", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            double valorPorQuestao = valorTotalProva / gabarito.Count;

            var listaResultados = new List<dynamic>();
            var historicoCorrecoes = new List<HistoricoCorrecao>();

            foreach (var aluno in alunos)
            {
                double nota = 0;
                var questoesAluno = new List<dynamic>();

                foreach (var resposta in aluno.Respostas)
                {
                    var questao = gabarito.FirstOrDefault(q => q.NumeroQuestao == resposta.NumeroQuestao);
                    if (questao != null)
                    {
                        bool acertou = string.Equals(questao.RespostaCorreta.Trim(), resposta.RespostaDada.Trim(), StringComparison.OrdinalIgnoreCase);

                        if (acertou)
                            nota += valorPorQuestao; // Agora usa o valor personalizado da prova

                        questoesAluno.Add(new
                        {
                            TextoQuestao = $"Q{resposta.NumeroQuestao}: {resposta.RespostaDada}",
                            Cor = acertou ? "#90EE90" : "#FFCCCB"
                        });

                        // Salvar no histórico
                       historicoCorrecoes.Add(new HistoricoCorrecao
                        {
                            AlunoId = aluno.Id,
                            Aluno = aluno.Nome, // Agora salva o nome também
                            NumeroQuestao = resposta.NumeroQuestao,
                            RespostaDada = resposta.RespostaDada,
                            Acertou = acertou,
                            NotaRecebida = acertou ? valorPorQuestao : 0,
                            DataCorrecao = DateTime.Now
                        });
                    }
                }

                listaResultados.Add(new
                {
                    Nome = aluno.Nome,
                    Nota = nota.ToString("F1"),
                    Questoes = questoesAluno
                });
            }

            // Salvar as correções no banco de histórico
            using (var historicoDb = new HistoricoContext())
            {
                historicoDb.HistoricoCorrecoes.AddRange(historicoCorrecoes);
                historicoDb.SaveChanges(); // Agora grava no banco separado
            }

            lstResultados.ItemsSource = listaResultados;
        }

        private void CarregarResultados()
        {
           var resultados = dbContext.Resultados.Include(r => r.Aluno).ToList();
           lstResultados.ItemsSource = resultados;
        }

        // Exportar Gabarito para Excel
        private void BtnExportarGabarito_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Arquivos Excel (*.xlsx)|*.xlsx",
                FileName = "Respostas_CorriJá.xlsx"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                GerarModeloExcel(saveFileDialog.FileName);
                MessageBox.Show("Modelo de gabarito exportado com sucesso!", "Exportação", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }

        private void GerarModeloExcel(string filePath)
        {

            ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

            // Obtém o número total de questões cadastradas no banco
            int totalQuestoes = dbContext.Gabaritos.Count();
            using (ExcelPackage package = new ExcelPackage())
            {
                ExcelWorksheet sheet = package.Workbook.Worksheets.Add("Gabarito");

                // Configurar cabeçalho
                sheet.Cells["A1"].Value = "Aluno";
                for (int i = 1; i <= totalQuestoes; i++)
                {
                    sheet.Cells[1, i + 1].Value = $"Q{i}";
                }

                // Estilização da linha de cabeçalho
                using (var range = sheet.Cells[1, 1, 1, totalQuestoes + 1])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                    range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    range.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }

                // Linha exemplo para o professor preencher
                sheet.Cells[2, 1].Value = "Digite o nome do aluno aqui";
                for (int i = 1; i <= totalQuestoes; i++)
                {
                    sheet.Cells[2, i + 1].Value = ""; // Espaços vazios para preenchimento
                }

                // Ajustar tamanho das colunas
                sheet.Cells.AutoFitColumns();

                // Salvar arquivo
                File.WriteAllBytes(filePath, package.GetAsByteArray());
            }
        }

        private void CarregarHistoricoCorrecoes()
        {
            var historico = historicoDbContext.HistoricoCorrecoes
           .OrderByDescending(h => h.DataCorrecao)
           .ToList();

            var listaResultados = historico
                .GroupBy(h => new { h.Aluno, DataCorrecao = h.DataCorrecao.ToString("dd/MM/yyyy HH:mm") }) // Agrupa por aluno e data exata
                .Select(grupo => new
                {
                    Nome = grupo.Key.Aluno,
                    NotaTotal = grupo.Sum(h => h.NotaRecebida).ToString("F1"), // Soma apenas as notas da MESMA correção
                    Data = grupo.Key.DataCorrecao, // Mostra a data correta
                    Questoes = grupo.Select(h => new
                    {
                        TextoQuestao = $"Q{h.NumeroQuestao}: {h.RespostaDada}",
                        Cor = h.Acertou ? "#90EE90" : "#FFCCCB",
                        Data = h.DataCorrecao.ToString("dd/MM/yyyy HH:mm")
                    }).ToList()
                })
                .ToList();

            lstHistoricoCorrecoes.ItemsSource = listaResultados;
        }

        // Evento para carregar os horários disponíveis ao escolher a data
        private void dtpDataCorrecao_SelectedDateChanged(object sender, SelectionChangedEventArgs e)
        {
            if (dtpDataCorrecao.SelectedDate == null)
                return;

            DateTime dataSelecionada = dtpDataCorrecao.SelectedDate.Value.Date;

            // Buscar os horários distintos, ignorando segundos para evitar duplicatas
            var horariosDisponiveis = historicoDbContext.HistoricoCorrecoes
            .Where(h => h.DataCorrecao.Date == dataSelecionada.Date) // Filtra apenas pela data
            .AsEnumerable() // Força a execução no lado do cliente
            .Select(h => h.DataCorrecao.ToString("HH:mm"))
            .Distinct()
            .OrderBy(h => h)
            .ToList();

            cmbHoraCorrecao.ItemsSource = horariosDisponiveis;
        }

        private void BtnHistorico_Click(object sender, RoutedEventArgs e)
        {
            // Verifica se uma data e um horário foram selecionados
            if (dtpDataCorrecao.SelectedDate == null || cmbHoraCorrecao.SelectedItem == null)
            {
                MessageBox.Show("Por favor, selecione uma data e um horário para exportar.", "Atenção", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Obtém a data selecionada
            DateTime dataSelecionada = dtpDataCorrecao.SelectedDate.Value;

            // Obtém a hora selecionada e converte para um formato DateTime
            string horaSelecionada = cmbHoraCorrecao.SelectedItem.ToString();
            if (!DateTime.TryParseExact(horaSelecionada, "HH:mm", null, System.Globalization.DateTimeStyles.None, out DateTime horarioSelecionado))
            {
                MessageBox.Show("Erro ao interpretar o horário selecionado.", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            // Criar um intervalo de tempo para comparar
            DateTime inicioFiltro = dataSelecionada.Date.AddHours(horarioSelecionado.Hour).AddMinutes(horarioSelecionado.Minute);
            DateTime fimFiltro = inicioFiltro.AddMinutes(1); // Pequeno intervalo para evitar diferenças de segundos

            // Filtrar os dados com base na data e hora selecionadas
            var historicoFiltrado = historicoDbContext.HistoricoCorrecoes
                .Where(h => h.DataCorrecao >= inicioFiltro && h.DataCorrecao < fimFiltro)
                .ToList();

            // Verifica se encontrou correções para o horário selecionado
            if (!historicoFiltrado.Any())
            {
                MessageBox.Show("Nenhuma correção encontrada para o horário selecionado.", "Aviso", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            // Configurar o diálogo de salvamento
            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Arquivo Excel (*.xlsx)|*.xlsx",
                Title = "Salvar Histórico de Correções",
                FileName = $"Historico_Correcao_{inicioFiltro:yyyy-MM-dd_HH-mm}.xlsx"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                try
                {
                    // Definir o contexto de licença antes de usar a biblioteca EPPlus
                    ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;

                    using (ExcelPackage package = new ExcelPackage())
                    {
                        ExcelWorksheet sheet = package.Workbook.Worksheets.Add("Histórico de Correções");

                        // Cabeçalhos da planilha
                        sheet.Cells["A1"].Value = "Nome do Aluno";
                        sheet.Cells["B1"].Value = "Número da Questão";
                        sheet.Cells["C1"].Value = "Resposta Dada";
                        sheet.Cells["D1"].Value = "Acertou?";
                        sheet.Cells["E1"].Value = "Nota Recebida";
                        sheet.Cells["F1"].Value = "Data da Correção";

                        // Estilização da linha de cabeçalho
                        using (var range = sheet.Cells[1, 1, 1, 6])
                        {
                            range.Style.Font.Bold = true;
                            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                            range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                            range.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                        }

                        int row = 2;

                        // Preenchendo a planilha com os dados filtrados
                        foreach (var item in historicoFiltrado)
                        {
                            sheet.Cells[row, 1].Value = item.Aluno;
                            sheet.Cells[row, 2].Value = item.NumeroQuestao;
                            sheet.Cells[row, 3].Value = item.RespostaDada;
                            sheet.Cells[row, 4].Value = item.Acertou ? "Sim" : "Não";
                            sheet.Cells[row, 5].Value = item.NotaRecebida;
                            sheet.Cells[row, 6].Value = item.DataCorrecao.ToString("dd/MM/yyyy HH:mm");
                            row++;
                        }

                        // Ajustar automaticamente as colunas
                        sheet.Cells.AutoFitColumns();

                        // Salvar o arquivo
                        File.WriteAllBytes(saveFileDialog.FileName, package.GetAsByteArray());

                        MessageBox.Show("Histórico exportado com sucesso!", "Exportação", MessageBoxButton.OK, MessageBoxImage.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Erro ao exportar o histórico: {ex.Message}", "Erro", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void ExportarHistoricoParaExcel()
        {
            if (OfficeOpenXml.ExcelPackage.LicenseContext != OfficeOpenXml.LicenseContext.NonCommercial)
            {
                OfficeOpenXml.ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
            }

            SaveFileDialog saveFileDialog = new SaveFileDialog
            {
                Filter = "Arquivos Excel (*.xlsx)|*.xlsx",
                FileName = "Historico_Correcao.xlsx"
            };

            if (saveFileDialog.ShowDialog() == true)
            {
                using (ExcelPackage package = new ExcelPackage())
                {
                    ExcelWorksheet sheet = package.Workbook.Worksheets.Add("Histórico de Correções");

                    // Configurar cabeçalho
                    sheet.Cells["A1"].Value = "Nome do Aluno";
                    sheet.Cells["B1"].Value = "Número da Questão";
                    sheet.Cells["C1"].Value = "Resposta Dada";
                    sheet.Cells["D1"].Value = "Acertou?";
                    sheet.Cells["E1"].Value = "Nota Recebida";
                    sheet.Cells["F1"].Value = "Data da Correção";

                    
                    var historico = historicoDbContext.HistoricoCorrecoes.Include(h => h.Aluno).OrderByDescending(h => h.DataCorrecao).ToList();
                    int row = 2;

                    foreach (var item in historico)
                    {
                        sheet.Cells[row, 1].Value = item.Aluno;
                        sheet.Cells[row, 2].Value = item.NumeroQuestao;
                        sheet.Cells[row, 3].Value = item.RespostaDada;
                        sheet.Cells[row, 4].Value = item.Acertou ? "Sim" : "Não";
                        sheet.Cells[row, 5].Value = item.NotaRecebida;
                        sheet.Cells[row, 6].Value = item.DataCorrecao;
                        sheet.Cells[row, 6].Style.Numberformat.Format = "dd/MM/yyyy HH:mm";
                        row++;
                    }

                    // Ajustar tamanho das colunas
                    sheet.Cells.AutoFitColumns();

                    // Salvar arquivo
                    File.WriteAllBytes(saveFileDialog.FileName, package.GetAsByteArray());

                    MessageBox.Show("Histórico exportado com sucesso!", "Exportação", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
        }

    }
}
