using ClosedXML.Excel;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Configuration;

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
                Title = "Выберите файл 4.xlsx для импорта"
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

                MessageBox.Show("Экспорт выполнен успешно!", "Готово",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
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
                    var items = group.ToList();

                    foreach (var client in items)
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
    }
}
