using _4333_BAR.Data;
using ClosedXML.Excel;
using Microsoft.EntityFrameworkCore;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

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
            var orders = ReadFromExcel("2.xlsx");
            try
            {
                using (var db = new AppDbContext())
                {
                    db.Database.SetCommandTimeout(300);
                    db.Orders.AddRange(orders);
                    db.SaveChanges();
                }
                MessageBox.Show("Успешно!");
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

            MessageBox.Show("Данные импортированы!");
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
                );

                ExportToExcel(grouped, "Export_Result.xlsx");
            }

            MessageBox.Show("Экспорт завершен!", "Успех",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void ExportToExcel(IEnumerable<IGrouping<string, Order>> groupedData, string path)
        {
            using (var workbook = new XLWorkbook())
            {
                foreach (var group in groupedData)
                {
                    var ws = workbook.Worksheets.Add(group.Key);

                    ws.Cell(1, 1).Value = "Id";
                    ws.Cell(1, 2).Value = "Код заказа";
                    ws.Cell(1, 3).Value = "Дата создания";
                    ws.Cell(1, 4).Value = "Код клиента";
                    ws.Cell(1, 5).Value = "Услуги";

                    ws.Range(1, 1, 1, 5).Style.Font.Bold = true;
                    ws.Range(1, 1, 1, 5).Style.Fill.BackgroundColor = XLColor.LightGray;

                    int row = 2;
                    foreach (var order in group)
                    {
                        ws.Cell(row, 1).Value = order.Id;
                        ws.Cell(row, 2).Value = order.OrderCode;
                        ws.Cell(row, 3).Value = order.CreatedDate;
                        ws.Cell(row, 3).Style.DateFormat.Format = "dd.MM.yyyy";
                        ws.Cell(row, 4).Value = order.ClientCode;
                        ws.Cell(row, 5).Value = order.Services;
                        row++;
                    }

                    ws.Columns().AdjustToContents();
                }

                workbook.SaveAs(path);
            }
        }
    }
}