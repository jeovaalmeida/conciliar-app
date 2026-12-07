using System;
using System.Globalization;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using OfficeOpenXml;
using ConciliarApp.Services;
using ConciliarApp.Models;

namespace ConciliarApp
{
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 4)
            {
                Console.WriteLine("Por favor, informe o formato do extrato (TXT ou PDF), o nome do cartão (ex: MASTER, VISA), o nome do arquivo de extrato e o nome da planilha (ex: 2025-03).");
                Console.WriteLine("Exemplo: TXT MASTER OUROCARD_MASTERCARD_INTERNATIONAL-Out_26.txt 2026-10");
                Console.WriteLine("Exemplo: PDF MASTER 2026-10-07_Fatura_..._BTG_MOBILE.pdf 2026-10");
                return;
            }

            string formato = args[0].ToUpper();
            string cartao = args[1].ToUpper();
            string nomeArquivoExtrato = args[2];
            string nomePlanilha = args[3];
            bool inserirLancamentos = args.Length > 4 && args[4].ToUpper() == "INSERIR";

            FormatoExtrato formatoExtrato;
            if (formato == "TXT")
                formatoExtrato = FormatoExtrato.TXT;
            else if (formato == "PDF")
                formatoExtrato = FormatoExtrato.PDF;
            else
            {
                Console.WriteLine($"Formato inválido: '{formato}'. Use TXT ou PDF.");
                return;
            }
            string caminhoOneDrive = @"C:\MyStuff\OneDrive\FileSync\"; // @"C:\Users\jeova\OneDrive\FileSync\";
            string caminhoArquivoExtrato = Path.Combine(caminhoOneDrive + "Extratos", nomeArquivoExtrato);

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            string caminhoArquivoExcel = caminhoOneDrive + @"_ControleFin\RecDesp-Fixas-Parc-2018-2026.xlsx";

            var conciliacaoService = new ConciliacaoService();

            Console.WriteLine($"\r\n{DateTime.Now} | Iniciando processamento | Planilha '{nomePlanilha}'");

            var lancamentosProcessados = conciliacaoService.ExtrairEMarcarLancamentos(caminhoArquivoExcel, caminhoArquivoExtrato, cartao, nomePlanilha, formatoExtrato);

            // Exibir todos os lançamentos do extrato
            conciliacaoService.ExibirLancamentosDoExtrato(lancamentosProcessados.LancamentosExtrato, nomeArquivoExtrato);

            // Exibir todos os lançamentos do Excel
            conciliacaoService.ExibirLancamentosDoExcel(lancamentosProcessados.LancamentosExcel, cartao, 0);

            // Exibir a diferença entre o Excel e o TXT
            conciliacaoService.ExibirDiferencaEntreExtratoEExcel(lancamentosProcessados.LancamentosExtrato.Count, lancamentosProcessados.LancamentosExcel.Count, lancamentosProcessados.LancamentosExtrato.Sum(l => l.Valor), lancamentosProcessados.LancamentosExcel.Sum(l => l.Valor));

            // Exibir lançamentos que estão no extrato e não estão no Excel
            conciliacaoService.ExibirLancamentosNoExtratoENaoNoExcel(lancamentosProcessados.LancamentosExtrato);

            // Exibir lançamentos que estão no Excel e não estão no extrato
            conciliacaoService.ExibirLancamentosNoExcelENaoNoExtrato(lancamentosProcessados.LancamentosExcel);

            // Exibir lançamentos que estão em ambos, mas têm diferença de valor de até 15 centavos
            conciliacaoService.ExibirLancamentosComPequenaDiferenca(lancamentosProcessados.LancamentosComPequenaDiferenca);

            // Inserir lançamentos do extrato que não estão no Excel, se o parâmetro INSERIR for fornecido
            if (inserirLancamentos)
            {
                var lancamentosQueNaoEstaoNoExcel = lancamentosProcessados.LancamentosExtrato.Where(l => !l.ExisteNoExcel).ToList();
                if (lancamentosQueNaoEstaoNoExcel.Any())
                {
                    conciliacaoService.InserirLancamentosNoExcel(caminhoArquivoExcel, lancamentosQueNaoEstaoNoExcel, lancamentosProcessados.LinhaInsercao, nomePlanilha);
                }
                else            
                {
                    Console.WriteLine("\r\nNão há lançamentos para inserir no Excel.");
                }
                    
            }
        }
    }
}