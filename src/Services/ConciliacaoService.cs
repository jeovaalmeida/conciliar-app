using System;
using System.Globalization;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using OfficeOpenXml;
using UglyToad.PdfPig;
using ConciliarApp.Extensions;
using ConciliarApp.Models;

namespace ConciliarApp.Services
{
    public enum FormatoExtrato
    {
        TXT,
        PDF
    }

    public class ConciliacaoService
    {
        // Métodos de extração
        
        public List<LancamentoExtrato> ExtrairLancamentosDoTxt(string caminhoArquivo)
        {
            try
            {
                var linhas = File.ReadAllLines(caminhoArquivo);
                List<LancamentoExtrato> lancamentosTxt = new();

                foreach (var linha in linhas)
                {
                    if (LinhaEhValida(linha))
                    {
                        var (parteData, descricao, parteValor) = ExtrairDadosDoLancamento(linha);

                        if (LancamentoEhValido(parteData, parteValor, out DateTime dataConvertida, out decimal valorConvertido))
                        {
                            lancamentosTxt.Add(new LancamentoExtrato
                            {
                                Data = dataConvertida,
                                Valor = valorConvertido,
                                Descricao = descricao.Truncate(47).PadRight(50, ' '),
                                ExisteNoExcel = false
                            });
                        }
                    }
                }

                return lancamentosTxt;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erro ao processar o arquivo TXT: {ex.Message}");
                return new List<LancamentoExtrato>();
            }
        }

        // Dispatcher: escolhe o parser conforme o formato do extrato
        public List<LancamentoExtrato> ExtrairLancamentosDoExtrato(string caminhoArquivo, FormatoExtrato formato)
        {
            return formato == FormatoExtrato.PDF
                ? ExtrairLancamentosDoPdf(caminhoArquivo)
                : ExtrairLancamentosDoTxt(caminhoArquivo);
        }

        private static readonly Dictionary<string, int> MesesAbreviados = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Jan"] = 1, ["Fev"] = 2, ["Mar"] = 3, ["Abr"] = 4, ["Mai"] = 5, ["Jun"] = 6,
            ["Jul"] = 7, ["Ago"] = 8, ["Set"] = 9, ["Out"] = 10, ["Nov"] = 11, ["Dez"] = 12
        };

        // O PdfPig extrai o texto da página sem quebras de linha, na ordem: valor, descrição, data
        // (ex.: "R$ 29,00Assados Da Mata18 Set"). A descrição não pode conter "R$",
        // o que evita capturar linhas de total ("Total do cartão: R$ 1.598,92...")
        // Grupo 1 captura o sinal opcional ("-") antes do R$; créditos/devoluções vêm com sinal negativo
        private static readonly Regex LancamentoPdfRegex = new(
            @"(-)?\s*R\$\s*([\d.]+,\d{2})((?:(?!R\$).)+?)(\d{1,2})\s+(Jan|Fev|Mar|Abr|Mai|Jun|Jul|Ago|Set|Out|Nov|Dez)",
            RegexOptions.Compiled);

        public List<LancamentoExtrato> ExtrairLancamentosDoPdf(string caminhoArquivo)
        {
            List<LancamentoExtrato> lancamentos = new();

            try
            {
                using (PdfDocument documento = PdfDocument.Open(caminhoArquivo))
                {
                    // Os lançamentos vêm a partir da página 3
                    for (int i = 2; i < documento.NumberOfPages; i++)
                    {
                        string texto = documento.GetPage(i + 1).Text;
                        if (string.IsNullOrWhiteSpace(texto))
                            continue;

                        // Os lançamentos terminam na seção "Taxas e encargos"; descarta o restante da página
                        int idx = texto.IndexOf("Taxas e encargos", StringComparison.OrdinalIgnoreCase);
                        if (idx >= 0)
                            texto = texto.Substring(0, idx);

                        foreach (Match match in LancamentoPdfRegex.Matches(texto))
                        {
                            // Grupo 1: sinal opcional ("-"); créditos/devoluções vêm com sinal negativo
                            bool ehCredito = match.Groups[1].Success;
                            decimal valor = decimal.Parse(match.Groups[2].Value, CultureInfo.GetCultureInfo("pt-BR"));
                            string descricao = match.Groups[3].Value.Trim();
                            int dia = int.Parse(match.Groups[4].Value);
                            int mes = MesesAbreviados[match.Groups[5].Value];

                            // O pagamento da fatura não deve ser conciliado; ignora
                            if (descricao.Contains("Pagamento de fatura", StringComparison.OrdinalIgnoreCase))
                                continue;

                            // Créditos (devoluções/cancelamentos) entram com valor negativo
                            if (ehCredito)
                                valor = -valor;

                            // Inferir o ano: ano corrente; se a data ficar no futuro, usa o ano anterior
                            int ano = DateTime.Now.Year;
                            DateTime data = new DateTime(ano, mes, dia);
                            if (data > DateTime.Now)
                                data = new DateTime(ano - 1, mes, dia);

                            lancamentos.Add(new LancamentoExtrato
                            {
                                Data = data,
                                Valor = valor,
                                Descricao = descricao.Truncate(47).PadRight(50, ' '),
                                ExisteNoExcel = false,
                                EhCredito = ehCredito
                            });
                        }
                    }

                    // Saldo da fatura anterior (página 2) compõe o total a pagar
                    if (documento.NumberOfPages >= 2)
                    {
                        string textoResumo = documento.GetPage(2).Text;
                        Match mSaldo = Regex.Match(textoResumo, @"Saldo fatura anterior e pagamentos\s*:?\s*R\$\s*([\d.]+,\d{2})");
                        if (mSaldo.Success)
                        {
                            decimal saldoAnterior = decimal.Parse(mSaldo.Groups[1].Value, CultureInfo.GetCultureInfo("pt-BR"));
                            if (saldoAnterior != 0m)
                            {
                                lancamentos.Add(new LancamentoExtrato
                                {
                                    Data = DateTime.Now,
                                    Valor = saldoAnterior,
                                    Descricao = "Saldo fatura anterior".PadRight(50, ' '),
                                    ExisteNoExcel = false,
                                    EhCredito = false
                                });
                            }
                        }
                    }
                }

                return lancamentos;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erro ao processar o arquivo PDF: {ex.Message}");
                return new List<LancamentoExtrato>();
            }
        }

        public HashSet<LancamentoExcel> ExtrairLancamentosDoExcel(string caminhoArquivo, string cartao, string nomePlanilha, FormatoExtrato formato, out int linhaInicial, out int linhaInsercao)
        {
            FileInfo arquivoInfo = new FileInfo(caminhoArquivo);
            linhaInicial = 0;
            linhaInsercao = 0;

            // O cabeçalho/rodapé da seção no Excel varia conforme o formato do extrato
            string cabecalhoSecao = formato == FormatoExtrato.PDF
                ? $"CARTÃO DE CRÉDITO: {cartao} (BANCO BTG)"
                : $"CARTÃO DE CRÉDITO: {cartao}";
            string rodapeSecao = formato == FormatoExtrato.PDF
                ? $"TOTAL ({cartao} BANCO BTG):"
                : $"TOTAL ({cartao}):";

            using (ExcelPackage pacote = new ExcelPackage(arquivoInfo))
            {
                ExcelWorksheet planilha = pacote.Workbook.Worksheets[nomePlanilha];
                int qtdLinhas = planilha.Dimension.Rows;
                bool encontrouCartaoDeCredito = false;
                HashSet<LancamentoExcel> lancamentosExcel = new();

                for (int linha = 1; linha <= qtdLinhas; linha++)
                {
                    string valor1aCelula = planilha.Cells[linha, 1].Text;
                    string valor2aCelula = planilha.Cells[linha, 2].Text;
                    string valor3aCelula = planilha.Cells[linha, 3].Text;

                    if (valor1aCelula.Equals(cabecalhoSecao, StringComparison.OrdinalIgnoreCase))
                    {
                        encontrouCartaoDeCredito = true;
                        linhaInicial = linha + 1;
                    }
                    else if (encontrouCartaoDeCredito && valor2aCelula.Equals(rodapeSecao, StringComparison.OrdinalIgnoreCase))
                    {
                        encontrouCartaoDeCredito = false;
                    }
                    else if (encontrouCartaoDeCredito)
                    {
                        string valor = planilha.Cells[linha, 6].Text;
                        string mesCorrente = DateTime.Now.Month.ToString("D2");
                        string mesAnterior = DateTime.Now.AddMonths(-1).ToString("MM");
                        // lê data do excel tratando datas com valor MM p/ mês corrente e M-1 para mês anterior
                        string data = planilha.Cells[linha, 7].Text.Replace("MM", mesCorrente).Replace("M-1", mesAnterior);
                        string valor4aCelula = planilha.Cells[linha, 4].Text;
                        var descricao = string.IsNullOrEmpty(valor4aCelula) ? $"{valor2aCelula} - {valor3aCelula}" : $"{valor3aCelula} - {valor4aCelula}";

                        if (LancamentoEhValido(data, valor, out DateTime dataConvertida, out decimal valorConvertido))
                        {
                            lancamentosExcel.Add(new LancamentoExcel
                            {
                                Data = dataConvertida,
                                Valor = valorConvertido,
                                Descricao = descricao.Truncate(47).PadRight(50, ' '),
                                DiferencaDePequenoValor = false,
                                NaoExisteNoExtrato = false
                            });
                        }

                        // Identificar a linha de inserção
                        if (valor2aCelula == "(novo - copiar/colar)")
                        {
                            linhaInsercao = linha;
                        }
                    }
                }

                return lancamentosExcel;
            }
        }

        public void ExibirLancamentosDoExtrato(List<LancamentoExtrato> lancamentosTxt, string nomeArquivoExtrato)
        {
            Console.WriteLine();
            Console.WriteLine($"LANÇAMENTOS DO EXTRATO: {lancamentosTxt.Count} | Arquivo: {nomeArquivoExtrato}");
            decimal valorTotal = 0;
            foreach (var lancamento in lancamentosTxt)
            {
                Console.WriteLine($"Data: {lancamento.Data.ToString("dd/MM/yyyy")}, Descrição: {lancamento.Descricao}, Valor: {lancamento.Valor.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
                valorTotal += lancamento.Valor;
            }
            Console.WriteLine($"Total Geral: {valorTotal.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        // Métodos de exibição
        public void ExibirLancamentosDoExcel(HashSet<LancamentoExcel> lancamentosExcel, string cartao, int linhaInicial)
        {
            Console.WriteLine();
            Console.WriteLine($"LANÇAMENTOS DO EXCEL: {lancamentosExcel.Count} | CARTÃO {cartao}");
            Console.WriteLine($"Iniciando a leitura dos lançamentos na linha {linhaInicial}");
            decimal valorTotal = 0;
            foreach (var lancamento in lancamentosExcel)
            {
                Console.WriteLine($"Data: {lancamento.Data.ToString("dd/MM/yyyy")}, Descrição: {lancamento.Descricao}, Valor: {lancamento.Valor.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
                valorTotal += lancamento.Valor;
            }
            Console.WriteLine($"Total Geral: {valorTotal.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        public void ExibirLancamentosNoExtratoENaoNoExcel(List<LancamentoExtrato> lancamentosExtrato)
        {
            var lancamentosNaoNoExcel = lancamentosExtrato.Where(l => !l.ExisteNoExcel).ToList();

            Console.WriteLine();
            Console.WriteLine($"LANÇAMENTOS NO EXTRATO E NÃO NO EXCEL: {lancamentosNaoNoExcel.Count}");
            decimal valorTotal = 0;
            foreach (var lancamento in lancamentosNaoNoExcel)
            {
                Console.WriteLine($"Data: {lancamento.Data.ToString("dd/MM/yyyy")}, Descrição: {lancamento.Descricao}, Valor: {lancamento.Valor.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
                valorTotal += lancamento.Valor;
            }
            Console.WriteLine($"Total Geral: {valorTotal.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        public void ExibirLancamentosNoExcelENaoNoExtrato(HashSet<LancamentoExcel> lancamentosExcel)
        {
            var lancamentosNaoNoExtrato = lancamentosExcel.Where(l => l.NaoExisteNoExtrato).ToList();

            Console.WriteLine();
            Console.WriteLine($"LANÇAMENTOS NO EXCEL E NÃO NO EXTRATO: {lancamentosNaoNoExtrato.Count}");
            decimal valorTotal = 0;
            foreach (var lancamento in lancamentosNaoNoExtrato)
            {
                Console.WriteLine($"Data: {lancamento.Data.ToString("dd/MM/yyyy")}, Descrição: {lancamento.Descricao}, Valor: {lancamento.Valor.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
                valorTotal += lancamento.Valor;
            }
            Console.WriteLine($"Total Geral: {valorTotal.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        public void ExibirDiferencaEntreExtratoEExcel(int qtdLancamentosTxt, int qtdLancamentosExcel, decimal totalTxt, decimal totalExcel)
        {
            Console.WriteLine();
            Console.WriteLine($"DIFERENÇA ENTRE EXTRATO x EXCEL (Extrato: {qtdLancamentosTxt}, Excel: {qtdLancamentosExcel})");
            var diferenca = Math.Abs(qtdLancamentosTxt - qtdLancamentosExcel);
            Console.WriteLine($"  Qtde de lançamentos: {diferenca}");
            Console.WriteLine($"  Valor: {Math.Abs(totalTxt - totalExcel).ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        public void ExibirLancamentosComPequenaDiferenca(List<(DateTime Data, string DescricaoExcel, string DescricaoExtrato, decimal ValorExcel, decimal ValorExtrato)> lancamentosComPequenaDiferenca)
        {
            Console.WriteLine();
            Console.WriteLine($"LANÇAMENTOS COM PEQUENA DIFERENÇA: {lancamentosComPequenaDiferenca.Count}");
            decimal valorTotalExcel = 0;
            decimal valorTotalExtrato = 0;

            foreach (var lancamento in lancamentosComPequenaDiferenca)
            {
                Console.WriteLine($"Data: {lancamento.Data.ToString("dd/MM/yyyy")}, Descrição: {lancamento.DescricaoExcel.Trim()} | {lancamento.DescricaoExtrato.Trim()}, Valor Excel: {lancamento.ValorExcel.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}, Valor Extrato: {lancamento.ValorExtrato.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
                valorTotalExcel += lancamento.ValorExcel;
                valorTotalExtrato += lancamento.ValorExtrato;
            }

            Console.WriteLine($"Total Geral Excel: {valorTotalExcel.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
            Console.WriteLine($"Total Geral Extrato: {valorTotalExtrato.ToString("C", CultureInfo.GetCultureInfo("pt-BR"))}");
        }

        private bool LancamentoEhValido(string data, string valor, out DateTime dataConvertida, out decimal valorConvertido)
        {
            dataConvertida = DateTime.MinValue;
            valorConvertido = 0;

            if (DateTime.TryParse(data, out dataConvertida) && decimal.TryParse(valor, out valorConvertido))
            {
                return true;
            }

            return false;
        }

        private bool LinhaEhValida(string linha)
        {
            // Ignorar linhas em branco, cabeçalhos e linhas que contêm "PGTO DEBITO CONTA"
            if (string.IsNullOrWhiteSpace(linha) || !char.IsDigit(linha[0]) || linha.Contains("PGTO DEBITO CONTA"))
            {
                return false;
            }

            return true;
        }

        public LancamentosProcessados ExtrairEMarcarLancamentos(string caminhoArquivoExcel, string caminhoArquivoExtrato, string cartao, string nomePlanilha, FormatoExtrato formato)
        {
            var lancamentosProcessados = new LancamentosProcessados
            {
                LancamentosExtrato = ExtrairLancamentosDoExtrato(caminhoArquivoExtrato, formato),
                LancamentosExcel = ExtrairLancamentosDoExcel(caminhoArquivoExcel, cartao, nomePlanilha, formato, out int linhaInicial, out int linhaInsercao),
                LancamentosComPequenaDiferenca = new List<(DateTime Data, string DescricaoExcel, string DescricaoExtrato, decimal ValorExcel, decimal ValorExtrato)>(),
                LinhaInsercao = linhaInsercao
            };

            foreach (var lancamentoTxt in lancamentosProcessados.LancamentosExtrato)
            {
                var lancamentoExcel = lancamentosProcessados.LancamentosExcel.FirstOrDefault(e => e.Data == lancamentoTxt.Data && e.Valor == lancamentoTxt.Valor);
                if (lancamentoExcel == null) // nao encontrou com data e valor exatos, procurar por aproximacao
                {
                    lancamentoExcel = lancamentosProcessados.LancamentosExcel.FirstOrDefault(e => e.Data == lancamentoTxt.Data && Math.Abs(e.Valor - lancamentoTxt.Valor) <= 0.3m);
                }
                if (lancamentoExcel != null)
                {
                    lancamentoTxt.ExisteNoExcel = (lancamentoExcel.Valor == lancamentoTxt.Valor);
                    lancamentoExcel.DiferencaDePequenoValor = !lancamentoTxt.ExisteNoExcel; // && (lancamentoExcel.Valor != lancamentoTxt.Valor);
                    if (lancamentoExcel.DiferencaDePequenoValor)
                    {
                        lancamentosProcessados.LancamentosComPequenaDiferenca.Add((
                            lancamentoExcel.Data,
                            lancamentoExcel.Descricao,
                            lancamentoTxt.Descricao,  
                            lancamentoExcel.Valor,
                            lancamentoTxt.Valor
                        ));
                    }
                }
            }

            foreach (var lancamentoExcel in lancamentosProcessados.LancamentosExcel)
            {
                if (!lancamentosProcessados.LancamentosExtrato.Any(t => t.Data == lancamentoExcel.Data && t.Valor == lancamentoExcel.Valor) && !lancamentoExcel.DiferencaDePequenoValor)
                {
                    lancamentoExcel.NaoExisteNoExtrato = true;
                }
            }

            return lancamentosProcessados;
        }

        private (string Data, string Descricao, string Valor) ExtrairDadosDoLancamento(string linha)
        {
            // temos 2 formatos de extrato:
            // - o extrato mensal
            // - o extrato de lançamentos da próxima fatura, que vem com a data neste formato: dd/MM
            // o layout muda um pouco pra cada um deles

            var ehLayoutLancFuturo =  linha.Substring(0, 9).EndsWith("   ");

            if (ehLayoutLancFuturo) 
            {
                var parteData = linha.Substring(0, 5) + "/" + DateTime.Now.Year;
                var dataAsDate = Convert.ToDateTime(parteData);
                if (dataAsDate > DateTime.Now)
                {
                    parteData = linha.Substring(0, 5) + "/" + (DateTime.Now.Year - 1);
                }
                var descricao = linha.Substring(9, linha.Length - 30).Trim();
                var parteValor = linha.Substring(linha.Length - 22, 12).Trim();
                return (parteData, descricao, parteValor);
            }
            else            
            {
                var parteData = linha.Substring(0, 10).Trim();
                var descricao = linha.Substring(10, linha.Length - 30).Trim();
                var parteValor = linha.Substring(linha.Length - 22, 12).Trim();
                return (parteData, descricao, parteValor);
            }
        }

        public void InserirLancamentosNoExcel(string caminhoArquivoExcel, List<LancamentoExtrato> lancamentosNaoNoExcel, int linhaInsercao, string nomePlanilha)
        {
            FileInfo arquivoInfo = new FileInfo(caminhoArquivoExcel);

            using (ExcelPackage pacote = new ExcelPackage(arquivoInfo))
            {
                ExcelWorksheet planilha = pacote.Workbook.Worksheets[nomePlanilha];

                if (linhaInsercao == 0)
                {
                    Console.WriteLine("Linha de inserção não encontrada.");
                    return;
                }

                CriarLinhasDuplicandoADeCopiarColar(lancamentosNaoNoExcel, linhaInsercao, planilha);

                // Inserir os lançamentos do extrato
                for (int i = 0; i < lancamentosNaoNoExcel.Count; i++)
                {
                    var lancamento = lancamentosNaoNoExcel[i];
                    int linhaAtual = linhaInsercao + i;

                    var (categoria, fornecedor) = ObterCategoriaEFornecedor(lancamento);

                    planilha.Cells[linhaAtual, 2].Value = categoria ?? string.Empty;
                    planilha.Cells[linhaAtual, 3].Value = fornecedor ?? lancamento.Descricao;
                    planilha.Cells[linhaAtual, 4].Value = string.Empty;
                    planilha.Cells[linhaAtual, 6].Value = lancamento.Valor;
                    planilha.Cells[linhaAtual, 7].Value = lancamento.Data.ToString("dd/MM/yyyy");

                    // Pintar a célula da linha inserida com fundo amarelo
                    planilha.Cells[linhaAtual, 1].Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    planilha.Cells[linhaAtual, 1].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Yellow);
                }

                // Ordenar as linhas inseridas pelas colunas B, C e F
                OrdenarLinhasInseridas(planilha, linhaInsercao, lancamentosNaoNoExcel.Count);

                // Salvar as alterações no arquivo Excel
                pacote.Save();

                Console.WriteLine($"\r\n{lancamentosNaoNoExcel.Count} lançamento(s) do extrato nao existente(s) no excel inserido(s) na planilha na linha {linhaInsercao}.");
            }
        }

        private void OrdenarLinhasInseridas(ExcelWorksheet planilha, int linhaInicial, int qtdLinhas)
        {
            if (qtdLinhas <= 1) return;

            int ultimaLinha = linhaInicial + qtdLinhas - 1;
            int colunas = planilha.Dimension.Columns;

            // Captura o conteúdo de cada linha inserida (valor OU fórmula, para preservar fórmulas)
            var linhas = new List<(int Origem, Dictionary<int, (object Valor, string Formula)> Celulas)>();
            for (int linha = linhaInicial; linha <= ultimaLinha; linha++)
            {
                var celulas = new Dictionary<int, (object, string)>();
                for (int col = 1; col <= colunas; col++)
                {
                    var celula = planilha.Cells[linha, col];
                    celulas[col] = (celula.Value, celula.Formula);
                }
                linhas.Add((linha, celulas));
            }

            // Ordena pelas colunas B (2), C (3) e F (6)
            linhas.Sort((a, b) =>
            {
                int cmp = CompararTexto(a.Celulas[2].Valor, b.Celulas[2].Valor);
                if (cmp != 0) return cmp;
                cmp = CompararTexto(a.Celulas[3].Valor, b.Celulas[3].Valor);
                if (cmp != 0) return cmp;
                return CompararNumero(a.Celulas[6].Valor, b.Celulas[6].Valor);
            });

            // Escreve de volta as linhas ordenadas, preservando fórmulas (ajustadas à nova linha)
            for (int i = 0; i < linhas.Count; i++)
            {
                int linhaDestino = linhaInicial + i;
                var (origem, celulas) = linhas[i];
                foreach (var kv in celulas)
                {
                    int col = kv.Key;
                    var (valor, formula) = kv.Value;
                    var celula = planilha.Cells[linhaDestino, col];
                    if (!string.IsNullOrEmpty(formula))
                        celula.Formula = TraduzirFormulaParaLinha(formula, origem, linhaDestino, col);
                    else
                        celula.Value = valor;
                }
            }
        }

        // Traduz uma fórmula em notação A1 de uma linha de origem para uma linha de destino,
        // ajustando as referências relativas de linha (ex.: K124 -> K126).
        private static string TraduzirFormulaParaLinha(string formulaA1, int deLinha, int paraLinha, int coluna)
        {
            if (string.IsNullOrEmpty(formulaA1) || deLinha == paraLinha)
                return formulaA1;
            string r1c1 = ExcelCellBase.TranslateToR1C1(formulaA1, deLinha, coluna);
            return ExcelCellBase.TranslateFromR1C1(r1c1, paraLinha, coluna);
        }

        private static int CompararTexto(object a, object b)
        {
            string sa = a?.ToString() ?? "";
            string sb = b?.ToString() ?? "";
            return string.Compare(sa, sb, StringComparison.OrdinalIgnoreCase);
        }

        private static int CompararNumero(object a, object b)
        {
            return ParaDecimal(a).CompareTo(ParaDecimal(b));
        }

        private static decimal ParaDecimal(object valor)
        {
            if (valor is decimal d) return d;
            if (valor is double dbl) return (decimal)dbl;
            if (valor is int i) return i;
            if (valor is long l) return (decimal)l;
            if (valor is float f) return (decimal)f;
            if (valor is short s) return s;
            if (valor is byte bt) return bt;
            return 0m;
        }

        private static void CriarLinhasDuplicandoADeCopiarColar(List<LancamentoExtrato> lancamentosNaoNoExcel, int linhaInsercao, ExcelWorksheet planilha)
        {
            // Inserir novas linhas
            planilha.InsertRow(linhaInsercao, lancamentosNaoNoExcel.Count, linhaInsercao);

            // Copiar o conteúdo da linha original para as novas linhas
            int linhaOrigem = linhaInsercao - 1;
            for (int i = 0; i < lancamentosNaoNoExcel.Count; i++)
            {
                int linhaAtual = linhaInsercao + i;
                for (int col = 1; col <= planilha.Dimension.Columns; col++)
                {
                    var celulaOrigem = planilha.Cells[linhaOrigem, col];
                    var celulaDestino = planilha.Cells[linhaAtual, col];
                    celulaDestino.StyleID = celulaOrigem.StyleID;

                    // Fórmulas: traduzir as referências relativas para a linha de destino
                    if (!string.IsNullOrEmpty(celulaOrigem.Formula))
                        celulaDestino.Formula = TraduzirFormulaParaLinha(celulaOrigem.Formula, linhaOrigem, linhaAtual, col);
                    else
                        celulaDestino.Value = celulaOrigem.Value;
                }
            }
        }

        private (string, string) ObterCategoriaEFornecedor(LancamentoExtrato lancamento)
        {
            RemoverCidadesDaDescricao(lancamento);
            var desc = NormalizarDescricao(lancamento.Descricao);

            if (desc.Contains("RDSAUDE") || desc.Contains("DROGASIL"))
                return ("Farmácia - Remédios - ", "Drogasil");
            else if (desc.Contains("FARMACIASGRUPOF27") || desc.Contains("ULTRAPOPULAR") || desc.Contains("FARMGRUPOMAIS"))
                return ("Farmácia - Remédios - ", lancamento.Descricao);
            else if (desc.Contains("DROGARIA"))
                return ("Farmácia - Remédios - ", null);
            else if (desc.Contains("AZPT"))
                return ("Farmácia - Remédios - ", "Freire");
            else if (desc.Contains("FARMACIA"))
                return ("Farmácia - Remédios - ", lancamento.Descricao);
            else if (desc.Contains("MSCAP"))
                return ("Loteria", "Ms Cap");
            else if (desc.Contains("STEAMGAMES") || desc.Contains("STEAMPURCHASE"))
                return ("Games - Pc", "Steam - **???**");
            else if (desc.Contains("LOCATELL"))
                return ("Veículos - Fox 2014 - Abastecimento", "Posto Locatelli");
            else if (desc.Contains("POSTOCARANDA"))
                return ("Veículos - Fox 2014 - Abastecimento", "Posto Carandá");
            else if (desc.Contains("COMBUSTIVE") || desc.Contains("AUTOPOSTOCARANDA") || desc.Contains("ABASTECEAI"))
                return ("Veículos - Fox 2014 - Abastecimento", null);
            else if (desc.Contains("SERTAOCOMMERCIAL") ||
                     desc.Contains("SERTAOCOMERCIALDE") ||
                     desc.Contains("ALVORADAMAT") ||
                     desc.Contains("CASADASCORE") ||
                     desc.Contains("PETELMATER") ||
                     desc.Contains("LIMAMAT") ||
                     desc.Contains("CASABELLA") ||
                     desc.Contains("CASADASCORES") ||
                     desc.Contains("LEROYMERLIN") ||
                     desc.Contains("ESPACOMIX") ||
                     desc.Contains("ADAOJOSEDASILVA"))
                return ("Material Construção - ", lancamento.Descricao);
            else if (desc.Contains("EBENEZERFRA") ||
                     desc.Contains("ASSADOSDAMATA") ||
                     desc.Contains("FRANGOKIDELICIA") ||
                     desc.Contains("COMIDACASEIRA") ||
                     desc.Contains("COMIDACASEIRA") ||
                     desc.Contains("ZACARIASFRANCISCODASILVALTDA") ||
                     desc.Contains("ASSADOSQDELICIA"))
                return ("Restaurante - Marmita", lancamento.Descricao);
            else if (desc.Contains("CUNHAPEREIRAALIMENTO"))
                return ("Restaurante - Marmita", "COMIDA CASEIRA");
            else if (desc.Contains("ANESIARESTAURANTE"))
                return ("Restaurante", "Anesia Restaurante");
            else if (desc.Contains("GALETERIA") || desc.Contains("RESTAURANTE"))
                return ("Restaurante", lancamento.Descricao);
            else if (desc.Contains("CHURRASCARIA"))
                return ("Restaurante - Churrascaria", lancamento.Descricao + "??");
            else if (desc.Contains("TRIGUEIRO") ||
                     desc.Contains("48232187MARIO") ||
                     desc.Contains("PANIFICADORAALIANCA") ||
                     desc.Contains("PADARIA"))
                return ("Padaria", lancamento.Descricao);
            else if (desc.Contains("EXPRESSSALGADINHOS"))
                return ("Lanche - Salgadinhos", "Express Salgadinhos");
            else if (desc.Contains("CACHORROQUENTEDOTUT") || desc.Contains("HOTDOGDOTUTU"))
                return ("Lanche", lancamento.Descricao);
            else if (desc.Contains("GRANDONALOURDES") ||
                     desc.Contains("MARSUPLANCHES") ||
                     desc.Contains("BURGERKING") ||
                     desc.Contains("BURGUERKING") ||
                     desc.Contains("DAVALECARDOSOLTDA"))
                return ("Lanche - Evelyn", lancamento.Descricao);
            else if (desc.Contains("LANCHE"))
                return ("Lanche", lancamento.Descricao + "??");
            else if (desc.Contains("PAGPOKO"))
                return ("Mercado", "Pag Poko");
            else if (desc.Contains("POKOLTDA"))
                return ("Mercado", lancamento.Descricao);
            else if (desc.Contains("MARIAAPARECIDAALV"))
                return ("Lanche", "Açai da Maria");
            else if (desc.Contains("ASSAI"))
                return ("Mercado", "Assaí");
            else if (desc.Contains("COMPER"))
                return ("Mercado", "Comper");
            else if (desc.Contains("RLSUPERMERCADOS") || desc.Contains("LUNARDI"))
                return ("Mercado", "Lunardi");
            else if (desc.Contains("EMPORIOLC") ||
                     desc.Contains("MP*DIOGO"))
                return ("Mercado", "Lúcia");
            else if (desc.Contains("MISTERJ"))
                return ("Cerveja", "Mister Júnior");
            else if (desc.Contains("ATACADAO"))
                return ("Mercado", "Atacadão");
            else if (desc.Contains("FORTATACADISTA"))
                return ("Mercado", "Fort Atacadista");
            else if (desc.Contains("DOMIRO"))
                return ("Restaurante - Carne Assada", "Miro");
            else if (desc.Contains("SUPERMERCADO"))
                return ("Mercado", lancamento.Descricao);
            else if (desc.Contains("PIZZARIA") || desc.Contains("PSABORDIVINO"))
                return ("Lazer - Pizza", lancamento.Descricao);
            else if (desc.Contains("DIRCECENTURION"))
                return ("Salão de Beleza - Rozi", "Dirce");
            else if (desc.Contains("BRUNAROSAOLIV"))
                return ("Salão de Beleza - Manicure - Rozi??", "Bruna");
            else if (desc.Contains("SHOPEE") || desc.Contains("TIKTOK") || desc.Contains("AMAZON"))
                return ("Compras Online", lancamento.Descricao);
            else if (desc.Contains("ALIANCAAGUA"))
                return ("Gás", "Aliança Gás ");
            else if (desc.Contains("GAS"))
                return ("Gás", lancamento.Descricao);
            else if (desc.Contains("ROBERTO"))
                return ("Sacolão", "Roberto Lopes");
            else if (desc.Contains("SODIVI"))
                return ("Software - Assinatura", "Só Dividendos");
            else if (desc.Contains("AMAZONADFREEFORPRI"))
                return ("Streaming - Remoção de Anúncios", "Amazon Prime");
            else if (desc.Contains("AMAZONPRIMEALUGUEL"))
                return ("Streaming - Aluguel de Filmes", "Amazon Prime");
             else if (desc.Contains("CAMPOGRANDEPARKING")
                || desc.Contains("ESTACIONAMENT")
                || desc.Contains("ALLPARKEMPREENDIMENTO")
                || desc.Contains("MEDPARK")
                || desc.Contains("SALA32"))
                return ("Estacionamento", lancamento.Descricao);

            return (null, null);
        }

        private static string NormalizarDescricao(string descricao)
        {
            if (string.IsNullOrEmpty(descricao)) return string.Empty;
            var normalizado = descricao.Trim().ToUpper().Normalize(System.Text.NormalizationForm.FormD);
            var sb = new System.Text.StringBuilder();
            foreach (var c in normalizado)
            {
                if (char.IsLetterOrDigit(c))
                    sb.Append(c);
            }
            return sb.ToString();
        }

        private void RemoverCidadesDaDescricao(LancamentoExtrato lancamento)
        {
            lancamento.Descricao = lancamento.Descricao.Trim();
            var pos = lancamento.Descricao.ToUpper().IndexOf("CAMPO GRANDE");
            if (pos == -1)
                pos = lancamento.Descricao.ToUpper().IndexOf("SAO PAULO");
            if (pos != -1)
                lancamento.Descricao = lancamento.Descricao.Substring(0, pos);
        }
    }

    public class LancamentosProcessados
    {
        public HashSet<LancamentoExcel> LancamentosExcel { get; set; }
        public List<LancamentoExtrato> LancamentosExtrato { get; set; }
        public List<(DateTime Data, string DescricaoExcel, string DescricaoExtrato, decimal ValorExcel, decimal ValorExtrato)> LancamentosComPequenaDiferenca { get; set; }
        public int LinhaInsercao { get; set; }
    }
}