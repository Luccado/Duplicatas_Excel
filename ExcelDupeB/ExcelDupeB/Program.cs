using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;

class Program
{
    static void Main()
    {
        string pasta = @"C:\Users\Lucca\RiderProjects\ExcelDupeB\ExcelDupeB\Input"; // Pasta do arquivo
        string arquivo = "dados.xlsx"; // Nome do arquivo
        string caminhoCompleto = Path.Combine(pasta, arquivo);
        string caminhoSaida = Path.Combine(pasta, "duplicatas.xlsx"); // Arquivo Excel para saída

        if (!File.Exists(caminhoCompleto))
        {
            Console.WriteLine("Arquivo não encontrado!");
            return;
        }

        var workbook = new XLWorkbook(caminhoCompleto);
        var planilha = workbook.Worksheets.Worksheet(1);

        var valores = new List<string>();

        foreach (var linha in planilha.RowsUsed().Skip(1)) // Ignora cabeçalho
        {
            string colR = linha.Cell(18).GetString().Trim(); // Coluna R = 18
            string colS = linha.Cell(19).GetString().Trim(); // Coluna S = 19
            string colAE = linha.Cell(31).GetString().Trim(); // Coluna AE = 31

            valores.Add($"{colR}|{colS}|{colAE}");
        }

        var duplicatas = valores
            .GroupBy(v => v)
            .Where(g => g.Count() > 1)
            .Select(g => new { Chave = g.Key, Quantidade = g.Count() - 1 }) 
            .ToList();


        var workbookSaida = new XLWorkbook();
        var planilhaSaida = workbookSaida.Worksheets.Add("Duplicatas");

        if (duplicatas.Any())
        {

            planilhaSaida.Cell(1, 1).Value = "Coluna R";
            planilhaSaida.Cell(1, 2).Value = "Coluna S";
            planilhaSaida.Cell(1, 3).Value = "Coluna AE";
            planilhaSaida.Cell(1, 4).Value = "Quantidade";


            planilhaSaida.Row(1).Style.Font.Bold = true;
            planilhaSaida.Row(1).Style.Fill.BackgroundColor = XLColor.LightGray;


            int linha = 2;
            foreach (var d in duplicatas)
            {
                var partes = d.Chave.Split('|');
                planilhaSaida.Cell(linha, 1).Value = partes[0];
                planilhaSaida.Cell(linha, 2).Value = partes[1];
                planilhaSaida.Cell(linha, 3).Value = partes[2];
                planilhaSaida.Cell(linha, 4).Value = d.Quantidade;
                linha++;
            }


            planilhaSaida.Columns().AdjustToContents();


            planilhaSaida.Row(1).InsertRowsAbove(1);
            planilhaSaida.Cell(1, 1).Value = $"Total de duplicatas encontradas: {duplicatas.Count}";
            planilhaSaida.Cell(1, 1).Style.Font.Bold = true;
            planilhaSaida.Range(1, 1, 1, 4).Merge();
        }
        else
        {
            planilhaSaida.Cell(1, 1).Value = "Nenhuma duplicata encontrada.";
        }

        workbookSaida.SaveAs(caminhoSaida);

        Console.WriteLine($"Quantidade de duplicatas encontradas: {duplicatas.Count}");
        Console.WriteLine($"Arquivo Excel criado em: {caminhoSaida}");
    }
}
