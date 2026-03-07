using ClosedXML.Excel;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Windows;
using System.Configuration;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace Group4333
{
    public partial class Guchetl4333 : Window
    {
        public Guchetl4333()
        {
            InitializeComponent();
            DatabaseService.EnsureTableExists();
        }

        private void Import_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "Excel Files|*.xlsx",
                Title = "Выберите файл для импорта"
            };

            if (ofd.ShowDialog() != true) return;

            try
            {
                string filePath = ofd.FileName;
                var clients = ReadExcelFile(filePath);
                foreach (var client in clients)
                {
                    DatabaseService.SaveClient(client);
                }
                MessageBox.Show($"Успешно импортировано {clients.Count} записей!", "Импорт",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка импорта: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void Export_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Files|*.xlsx",
                FileName = "Export_Result.xlsx",
                Title = "Сохранить файл экспорта"
            };

            if (sfd.ShowDialog() != true) return;

            try
            {
                var allClients = DatabaseService.GetAllClients();
                var groupedData = allClients.GroupBy(c => c.LoginType);
                ExportToExcel(groupedData, sfd.FileName);
                MessageBox.Show("Экспорт в Excel выполнен успешно!", "Готово",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void json_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "JSON Files|*.json",
                Title = "Выберите файл JSON для импорта"
            };

            if (ofd.ShowDialog() != true) return;

            try
            {
                string filePath = ofd.FileName;
                string jsonContent = File.ReadAllText(filePath);

                var clients = JsonSerializer.Deserialize<List<ClientData>>(jsonContent);

                if (clients == null || clients.Count == 0)
                {
                    MessageBox.Show("Файл JSON пуст или имеет неверный формат.", "Ошибка",
                        MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                foreach (var client in clients)
                {
                    DatabaseService.SaveClient(client);
                }

                MessageBox.Show($"Успешно импортировано {clients.Count} записей из JSON!", "Импорт JSON",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка импорта JSON: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void word_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Word Files|*.docx",
                FileName = "Export_Result.docx",
                Title = "Сохранить файл Word"
            };

            if (sfd.ShowDialog() != true) return;

            try
            {
                var allClients = DatabaseService.GetAllClients();
                var groupedData = allClients.GroupBy(c => c.LoginType).ToList();

                ExportToWord(groupedData, sfd.FileName);

                MessageBox.Show("Экспорт в Word выполнен успешно!", "Готово",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта в Word: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private List<ClientData> ReadExcelFile(string filePath)
        {
            var clients = new List<ClientData>();
            using (var workbook = new XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheet(1);
                var range = worksheet.RangeUsed();
                for (int row = 1; row <= range.RowCount(); row++)
                {
                    var client = new ClientData
                    {
                        ClientCode = worksheet.Cell(row, 1).GetValue<int>(),
                        Position = worksheet.Cell(row, 2).GetValue<string>(),
                        Login = worksheet.Cell(row, 3).GetValue<string>(),
                        LoginType = worksheet.Cell(row, 4).GetValue<string>()
                    };
                    clients.Add(client);
                }
            }
            return clients;
        }

        private void ExportToExcel(IEnumerable<IGrouping<string, ClientData>> groupedData, string filePath)
        {
            using (var workbook = new XLWorkbook())
            {
                foreach (var group in groupedData)
                {
                    string sheetName = string.IsNullOrEmpty(group.Key) ? "Unknown" : group.Key;
                    sheetName = new string(sheetName.Where(c => !":/?*[]".Contains(c)).ToArray());
                    if (sheetName.Length > 31) sheetName = sheetName.Substring(0, 31);

                    var worksheet = workbook.Worksheets.Add(sheetName);
                    worksheet.Cell(1, 1).Value = "Код клиента";
                    worksheet.Cell(1, 2).Value = "Должность";
                    worksheet.Cell(1, 3).Value = "Логин";
                    worksheet.Range(1, 1, 1, 3).Style.Font.Bold = true;

                    int currentRow = 2;
                    foreach (var client in group)
                    {
                        worksheet.Cell(currentRow, 1).Value = client.ClientCode;
                        worksheet.Cell(currentRow, 2).Value = client.Position ?? "";
                        worksheet.Cell(currentRow, 3).Value = client.Login ?? "";
                        currentRow++;
                    }
                }
                workbook.SaveAs(filePath);
            }
        }

        private void ExportToWord(List<IGrouping<string, ClientData>> groupedData, string filePath)
        {
            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new Document();
                Body body = mainPart.Document.AppendChild(new Body());

                foreach (var group in groupedData)
                {
                    string categoryName = string.IsNullOrEmpty(group.Key) ? "Без категории" : group.Key;

                    Paragraph titlePara = body.AppendChild(new Paragraph());
                    Run titleRun = titlePara.AppendChild(new Run());
                    titleRun.AppendChild(new Text(categoryName));
                    titleRun.AppendChild(new Break());

                    Paragraph pageBreakPara = body.AppendChild(new Paragraph());
                    Run pageBreakRun = pageBreakPara.AppendChild(new Run());
                    pageBreakRun.AppendChild(new Break() { Type = BreakValues.Page });

                    Table table = CreateTable(body);
                    TableHeader(table);

                    int rowCount = 0;
                    foreach (var client in group)
                    {
                        TableRow row = new TableRow();
                        row.Append(CreateCell(client.ClientCode.ToString()));
                        row.Append(CreateCell(client.Position ?? ""));
                        row.Append(CreateCell(client.Login ?? ""));
                        table.Append(row);
                        rowCount++;
                    }

                    Paragraph countPara = body.AppendChild(new Paragraph());
                    Run countRun = countPara.AppendChild(new Run());
                    countRun.AppendChild(new Text($"Всего записей в категории: {rowCount}"));
                    countRun.AppendChild(new Break());
                    countRun.AppendChild(new Break());
                }

                mainPart.Document.Save();
            }
        }

        private Table CreateTable(Body body)
        {
            Table table = body.AppendChild(new Table());
            TableProperties tblProp = new TableProperties(
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4 },
                    new BottomBorder { Val = BorderValues.Single, Size = 4 },
                    new LeftBorder { Val = BorderValues.Single, Size = 4 },
                    new RightBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }
                )
            );
            table.AppendChild(tblProp);
            return table;
        }

        private void TableHeader(Table table)
        {
            TableRow headerRow = new TableRow();
            headerRow.Append(CreateCell("Код клиента", true));
            headerRow.Append(CreateCell("Должность", true));
            headerRow.Append(CreateCell("Логин", true));
            table.Append(headerRow);
        }

        private TableCell CreateCell(string text, bool isHeader = false)
        {
            TableCell cell = new TableCell();
            Paragraph para = new Paragraph();
            Run run = new Run();
            run.AppendChild(new Text(text));

            if (isHeader)
            {
                run.AppendChild(new RunProperties(new Bold()));
            }

            para.Append(run);
            cell.Append(para);
            return cell;
        }
    }
}