using _4333_BAR.Data;
using ClosedXML.Excel;
using Microsoft.EntityFrameworkCore;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Xceed.Document.NET;
using Xceed.Words.NET;

namespace _4333_BAR
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }
        private void ImportBtn_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "JSON files (*.json)|*.json",
                Title = "Выберите JSON-файл для импорта"
            };

            if (openFileDialog.ShowDialog() != true)
                return;

            try
            {
                var jsonContent = File.ReadAllText(openFileDialog.FileName);

                var options = new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true,
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase
                };

                var orders = JsonSerializer.Deserialize<List<Order>>(jsonContent, options);

                using (var db = new AppDbContext())
                {
                    db.Database.SetCommandTimeout(300);
                    db.Orders.AddRange(orders);
                    db.SaveChanges();
                }

                MessageBox.Show("Данные успешно импортированы!", "Успех",
                    MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (JsonException ex)
            {
                MessageBox.Show($"Ошибка десериализации JSON: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch (Microsoft.EntityFrameworkCore.DbUpdateException ex)
            {
                var inner = ex.InnerException?.Message ?? "Нет внутренней ошибки";
                MessageBox.Show($"Ошибка БД: {inner}", "DbUpdateException",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Общая ошибка: {ex.Message}", "Ошибка",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private List<Order> ReadFromExcel(string fileName)
        {
            var orders = new List<Order>();

            string filePath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, fileName);

            if (!System.IO.File.Exists(filePath))
            {
                var openFileDialog = new Microsoft.Win32.OpenFileDialog
                {
                    Filter = "Excel files (*.xlsx)|*.xlsx",
                    Title = "Выберите файл для импорта"
                };

                if (openFileDialog.ShowDialog() != true)
                    return orders;

                filePath = openFileDialog.FileName;
            }

            using (var workbook = new ClosedXML.Excel.XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheet(1);
                var range = worksheet.RangeUsed();

                for (int row = 2; row <= range.RowCount(); row++)
                {
                    string dateStr = worksheet.Cell(row, 2).GetValue<string>();
                    DateTime createdDate;

                    if (!DateTime.TryParse(dateStr, out createdDate))
                    {
                        if (!DateTime.TryParseExact(dateStr, "dd.MM.yyyy",
                            System.Globalization.CultureInfo.InvariantCulture,
                            System.Globalization.DateTimeStyles.None, out createdDate))
                        {
                            createdDate = DateTime.MinValue;
                        }
                    }

                    string rentalTimeStr = worksheet.Cell(row, 5).GetValue<string>();
                    decimal rentalTime;
                    decimal.TryParse(rentalTimeStr,
                        System.Globalization.NumberStyles.Any,
                        System.Globalization.CultureInfo.InvariantCulture,
                        out rentalTime);

                    orders.Add(new Order
                    {
                        OrderCode = worksheet.Cell(row, 1).GetValue<string>(),
                        CreatedDate = createdDate,
                        ClientCode = worksheet.Cell(row, 3).GetValue<string>(),
                        Services = worksheet.Cell(row, 4).GetValue<string>(),
                        RentalTime = rentalTime
                    });
                }
            }

            return orders;
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            using (var db = new AppDbContext())
            {
                var allOrders = db.Orders.ToList();

                var grouped = allOrders.GroupBy(o =>
                    o.RentalTime <= 24 ? "До 24 часов" :
                    o.RentalTime <= 72 ? "24-72 часа" : "Более 72 часов"
                ).OrderBy(g => g.Key);

                ExportToWord(grouped, "Export_Result.docx");
            }

            MessageBox.Show("Экспорт в Word завершён!", "Успех",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void ExportToWord(IEnumerable<IGrouping<string, Order>> groupedData, string path)
        {
            using (var doc = DocX.Create(path))
            {
                bool isFirstSection = true;

                foreach (var group in groupedData)
                {
                    if (!isFirstSection)
                    {
                        doc.InsertSectionPageBreak();
                    }
                    isFirstSection = false;

                    var sortedOrders = group.OrderBy(o => o.CreatedDate).ToList();

                    var header = doc.InsertParagraph();
                    header.Append($"Категория: {group.Key}")
                          .Bold()
                          .FontSize(16)
                          .SpacingAfter(20);

                    var table = doc.AddTable(sortedOrders.Count + 2, 5);
                    table.Design = TableDesign.TableGrid;

                    table.Rows[0].Cells[0].Paragraphs.First().Append("Id").Bold();
                    table.Rows[0].Cells[1].Paragraphs.First().Append("Код заказа").Bold();
                    table.Rows[0].Cells[2].Paragraphs.First().Append("Дата создания").Bold();
                    table.Rows[0].Cells[3].Paragraphs.First().Append("Код клиента").Bold();
                    table.Rows[0].Cells[4].Paragraphs.First().Append("Услуги").Bold();

                    for (int i = 0; i < sortedOrders.Count; i++)
                    {
                        var order = sortedOrders[i];
                        int rowIdx = i + 1;

                        table.Rows[rowIdx].Cells[0].Paragraphs.First().Append(order.Id.ToString());
                        table.Rows[rowIdx].Cells[1].Paragraphs.First().Append(order.OrderCode ?? "");
                        table.Rows[rowIdx].Cells[2].Paragraphs.First().Append(order.CreatedDate.ToString("dd.MM.yyyy"));
                        table.Rows[rowIdx].Cells[3].Paragraphs.First().Append(order.ClientCode ?? "");
                        table.Rows[rowIdx].Cells[4].Paragraphs.First().Append(order.Services ?? "");
                    }

                    int lastRowIdx = sortedOrders.Count + 1;
                    var firstDate = sortedOrders.First().CreatedDate.ToString("dd.MM.yyyy");
                    var lastDate = sortedOrders.Last().CreatedDate.ToString("dd.MM.yyyy");

                    table.Rows[lastRowIdx].Cells[0].Width = 800;
                    table.Rows[lastRowIdx].Cells[1].Width = 1;
                    table.Rows[lastRowIdx].Cells[2].Width = 1;
                    table.Rows[lastRowIdx].Cells[3].Width = 1;
                    table.Rows[lastRowIdx].Cells[4].Width = 1;

                    table.Rows[lastRowIdx].Cells[0].Paragraphs.First()
                        .Append($"Первый заказ: {firstDate} | Последний заказ: {lastDate}")
                        .Italic();

                    doc.InsertTable(table);
                }

                doc.Save();
            }
        }
    }
}