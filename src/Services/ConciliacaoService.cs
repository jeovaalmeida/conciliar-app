using System;
using System.Globalization;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using OfficeOpenXml;
using ConciliarApp.Extensions;
using ConciliarApp.Models;

namespace ConciliarApp.Services
{
    public class ConciliacaoService
    {
        // Métodos de extração
        
        public List<LancamentoExtrato> ExtrairLancamentosDoExtrato(string caminhoArquivo)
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

        public HashSet<LancamentoExcel> ExtrairLancamentosDoExcel(string caminhoArquivo, string cartao, string nomePlanilha, out int linhaInicial, out int linhaInsercao)
        {
            FileInfo arquivoInfo = new FileInfo(caminhoArquivo);
            linhaInicial = 0;
            linhaInsercao = 0;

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

                    if (valor1aCelula.Equals($"CARTÃO DE CRÉDITO: {cartao}", StringComparison.OrdinalIgnoreCase))
                    {
                        encontrouCartaoDeCredito = true;
                        linhaInicial = linha + 1;
                    }
                    else if (encontrouCartaoDeCredito && valor2aCelula.Equals($"TOTAL ({cartao}):", StringComparison.OrdinalIgnoreCase))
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

        public LancamentosProcessados ExtrairEMarcarLancamentos(string caminhoArquivoExcel, string caminhoArquivoExtrato, string cartao, string nomePlanilha)
        {
            var lancamentosProcessados = new LancamentosProcessados
            {
                LancamentosExtrato = ExtrairLancamentosDoExtrato(caminhoArquivoExtrato),
                LancamentosExcel = ExtrairLancamentosDoExcel(caminhoArquivoExcel, cartao, nomePlanilha, out int linhaInicial, out int linhaInsercao),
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

                // Salvar as alterações no arquivo Excel
                pacote.Save();

                Console.WriteLine($"\r\n{lancamentosNaoNoExcel.Count} lançamento(s) do extrato nao existente(s) no excel inserido(s) na planilha na linha {linhaInsercao}.");
            }
        }

        private static void CriarLinhasDuplicandoADeCopiarColar(List<LancamentoExtrato> lancamentosNaoNoExcel, int linhaInsercao, ExcelWorksheet planilha)
        {
            // Inserir novas linhas
            planilha.InsertRow(linhaInsercao, lancamentosNaoNoExcel.Count, linhaInsercao);

            // Copiar o conteúdo da linha original para as novas linhas
            for (int i = 0; i < lancamentosNaoNoExcel.Count; i++)
            {
                int linhaAtual = linhaInsercao + i;
                for (int col = 1; col <= planilha.Dimension.Columns; col++)
                {
                    planilha.Cells[linhaAtual, col].Value = planilha.Cells[linhaInsercao - 1, col].Value;
                    planilha.Cells[linhaAtual, col].StyleID = planilha.Cells[linhaInsercao - 1, col].StyleID;

                    // Ajustar as fórmulas para referenciar a linha correta
                    if (!string.IsNullOrEmpty(planilha.Cells[linhaInsercao - 1, col].Formula))
                    {
                        planilha.Cells[linhaAtual, col].FormulaR1C1 = planilha.Cells[linhaInsercao - 1, col].FormulaR1C1;
                    }
                }
            }
        }

        private (string, string) ObterCategoriaEFornecedor(LancamentoExtrato lancamento)
        {
            RemoverCidadesDaDescricao(lancamento);

            if (lancamento.Descricao.Contains("RDSAUDE") || lancamento.Descricao.Contains("DROGASIL"))
                return ("Farmácia - Remédios - ", "Drogasil");
            else if (lancamento.Descricao.Contains("Farmacias Grupo F27") || lancamento.Descricao.Contains("ULTRA POPULAR"))
                return ("Farmácia - Remédios - ", lancamento.Descricao);
            else if (lancamento.Descricao.Contains("DROGARIA"))
                return ("Farmácia - Remédios - ", null);
            else if (lancamento.Descricao.Contains("AZPT"))
                return ("Farmácia - Remédios - ", "Freire");
            else if (lancamento.Descricao.ToLower().Contains("farm ") || lancamento.Descricao.ToLower().Contains("farmacia"))
                return ("Farmácia - Remédios - ", lancamento.Descricao);
            else if (lancamento.Descricao.Contains("MSCAP"))
                return ("Loteria", "Ms Cap");
            else if (lancamento.Descricao.Contains("STEAMGAMES") || lancamento.Descricao.Contains("STEAM PURCHASE"))
                return ("Games - Pc", "Steam - **???**");
            else if (lancamento.Descricao.Contains("LOCATELL"))
                return ("Veículos - Fox 2014 - Abastecimento", "Posto Locatelli");
            else if (lancamento.Descricao.Contains("POSTO CARANDA"))
                return ("Veículos - Fox 2014 - Abastecimento", "Posto Carandá");
            else if (lancamento.Descricao.Contains("COMBUSTIVE") || lancamento.Descricao.Contains("AUTO POSTO CARANDA") || lancamento.Descricao.ToUpper().Contains("ABASTECE AI"))
                return ("Veículos - Fox 2014 - Abastecimento", null);
            else if (lancamento.Descricao.Contains("SERTAO COMERCIAL") ||
                     lancamento.Descricao.Contains("CASA DAS CORE") ||
                     lancamento.Descricao.Contains("PETEL MATER") ||
                     lancamento.Descricao.Contains("LIMA MAT") ||
                     lancamento.Descricao.Contains("CASABELLA") ||
                     lancamento.Descricao.Contains("CASA DAS CORES") ||
                     lancamento.Descricao.Contains("LEROY MERLIN") ||
                     lancamento.Descricao.ToUpper().Contains("ESPACOMIX") ||
                     lancamento.Descricao.Contains("AdaoJoseDaSilva")
                     )
                return ("Material Construção - ", lancamento.Descricao);
            else if (lancamento.Descricao.Contains("EbenezerFrangoAss") ||
                     lancamento.Descricao.ToUpper().Contains("ASSADOS DA MATA") ||
                     lancamento.Descricao.ToUpper().Contains("FRANGOKIDELICIA") ||
                     lancamento.Descricao.ToUpper().Contains("COMIDACASEIRA") ||
                     lancamento.Descricao.ToUpper().Contains("COMIDA CASEIRA") ||
                     lancamento.Descricao.ToUpper().Contains("ASSADOS Q DELICIA"))
                return ("Restaurante - Marmita", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("CUNHA PEREIRA ALIMENTO"))
                return ("Restaurante - Marmita", "COMIDA CASEIRA");
            else if (lancamento.Descricao.Contains("ANESIA RESTAURANTE"))
                return ("Restaurante", "Anesia Restaurante");
            else if (lancamento.Descricao.ToUpper().Contains("GALETERIA") || lancamento.Descricao.ToUpper().Contains("RESTAURANTE"))
                return ("Restaurante", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("CHURRASCARIA"))
                return ("Restaurante - Churrascaria", lancamento.Descricao + "??");
            else if (lancamento.Descricao.Contains("TRIGUEIRO") ||
                     lancamento.Descricao.ToUpper().Contains("48232187MARIO") ||
                     lancamento.Descricao.ToUpper().Contains("PANIFICADORA ALIANCA") ||
                     lancamento.Descricao.ToLower().Contains("padaria"))
                return ("Padaria", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("EXPRESS SALGADINHOS"))
                return ("Lanche - Salgadinhos", "Express Salgadinhos");
            else if (lancamento.Descricao.Contains("CACHORRO QUENTE DO TUT"))
                return ("Lanche", lancamento.Descricao);
            else if (lancamento.Descricao.Contains("GRAN DONA LOURDES") ||
                     lancamento.Descricao.Contains("MARSUPS LANCHES") ||
                     lancamento.Descricao.Contains("BURGER KING") ||
                     lancamento.Descricao.Contains("BURGUER KING") ||
                     lancamento.Descricao.Contains("DAVALO E CARDOSO LTDA"))
                return ("Lanche - Evelyn", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("LANCHE"))
                return ("Lanche", lancamento.Descricao + "??");
            else if (lancamento.Descricao.Contains("PAG POKO"))
                return ("Mercado", "Pag Poko");
            else if (lancamento.Descricao.ToLower().Contains("mariaaparecidaalv"))
                return ("Lanche", "Açai da Maria");
            else if (lancamento.Descricao.Contains("ASSAI"))
                return ("Mercado", "Assaí");
            else if (lancamento.Descricao.Contains("COMPER"))
                return ("Mercado", "Comper");
            else if (lancamento.Descricao.Contains("R L SUPERMERCADOS") || lancamento.Descricao.ToUpper().Contains("LUNARDI"))
                return ("Mercado", "Lunardi");
            else if (lancamento.Descricao.Contains("EMPORIOLC") ||
                     lancamento.Descricao.Contains("MP *DIOGO"))
                return ("Mercado", "Lúcia");
            else if (lancamento.Descricao.Contains("MISTER J"))
                return ("Cerveja", "Mister Júnior");
            else if (lancamento.Descricao.Contains("ATACADAO"))
                return ("Mercado", "Atacadão");
            else if (lancamento.Descricao.Contains("MERCADINHO DO MIRO"))
                return ("Restaurante - Carne Assada", "Miro");
            else if (lancamento.Descricao.Contains("SUPERMERCADO"))
                return ("Mercado", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("PIZZARIA"))
                return ("Lazer - Pizzaria", lancamento.Descricao);
            else if (lancamento.Descricao.Contains("DirceCenturion"))
                return ("Salão de Beleza - Rozi", "Dirce");
            else if (lancamento.Descricao.Contains("SHOPEE"))
                return ("Diversos - Compras Online", "Shopee");
            else if (lancamento.Descricao.Contains("AMAZON BR"))
                return ("Diversos - Compras Online", "Amazon");
            else if (lancamento.Descricao.Contains("ALIANCAAGUA"))
                return ("Gás", "Aliança Gás ");
            else if (lancamento.Descricao.ToUpper().Contains("GAS"))
                return ("Gás", lancamento.Descricao);
            else if (lancamento.Descricao.ToUpper().Contains("ROBERTO"))
                return ("Sacolão", "Roberto Lopes");
            else if (lancamento.Descricao.ToUpper().Contains(" SODIVI"))
                return ("Software - Assinatura", "Só Dividendos");
            else if (lancamento.Descricao.ToUpper().Contains("AMAZON AD FREE FOR PRI"))
                return ("Streaming - Remoção de Anúncios", "Amazon Prime");
            else if (lancamento.Descricao.ToUpper().Contains("AMAZON PRIME ALUGUEL"))
                return ("Streaming - Aluguel de Filmes", "Amazon Prime");
             else if (lancamento.Descricao.ToUpper().Contains("CAMPO GRANDE PARKING")
                || lancamento.Descricao.ToUpper().Contains("ESTACIONAMENT")
                || lancamento.Descricao.ToUpper().Contains("ALLPARK EMPREENDIMENTO")
                || lancamento.Descricao.ToUpper().Contains("MEDPARK")
                || lancamento.Descricao.ToUpper().Contains("SALA32"))
                return ("Estacionamento", lancamento.Descricao);

            return (null, null);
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