using Group4333.Database;
using Group4333.Excel;
using Group4333.Models;
using Microsoft.Win32;
using OfficeOpenXml;
using System.Linq;
using System.Windows;
using Newtonsoft.Json;

namespace Group4333
{
    public partial class MainWindow : Window
    {
        private JsonImporter jsonImporter;
        private WordExporter wordExporter;
        private DatabaseHelper dbHelper;
        private ExcelImporter excelImporter;
        private ExcelExporter excelExporter;
        private List<Service> currentServices;
        public MainWindow()
        {
            InitializeComponent();
            dbHelper = new DatabaseHelper();
            excelImporter = new ExcelImporter();
            excelExporter = new ExcelExporter();
            jsonImporter = new JsonImporter();      
            wordExporter = new WordExporter();

            try
            {
                dbHelper.CreateTable();
                UpdateStatus("Готов к работе", "Gray");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка инициализации БД: {ex.Message}", "Red");
            }
        }

        private void ShowJsonData(List<Service> services)
        {
            string message = "📦 Данные из JSON:\n\n";
            foreach (var service in services)
            {
                message += $"• {service.Name}\n";
                message += $"  Тип: {service.Type}, Цена: {service.Price}₽\n";
            }
            MessageBox.Show(message, "JSON данные");
        }
        private void ImportButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                openFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*";
                openFileDialog.Title = "Выберите файл 1.xlsx";

                if (openFileDialog.ShowDialog() == true)
                {
                    UpdateStatus("Импортируем данные...", "Blue");

                    currentServices = excelImporter.ImportFromFile(openFileDialog.FileName);

                    dbHelper.SaveServices(currentServices);

                    ServicesListBox.ItemsSource = currentServices;

                    UpdateStatus($"Импортировано {currentServices.Count} услуг", "Green");

                    var grouped = excelImporter.GroupByType(currentServices);
                    string stats = string.Join(", ", grouped.Keys.Select(k => $"{k}: {grouped[k].Count}"));
                    MessageBox.Show($"Импорт завершен!\n\nГруппы:\n{stats}", "Успех");

                }
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}", "Red");
                MessageBox.Show($"Ошибка при импорте: {ex.Message}", "Ошибка");
            }
        }

        private void ExportButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var services = dbHelper.GetAllServices();

                if (services.Count == 0)
                {
                    MessageBox.Show("Сначала импортируйте данные!", "Предупреждение");
                    return;
                }

                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
                saveFileDialog.FileName = "export_services.xlsx";
                saveFileDialog.Title = "Сохранить файл Excel";

                if (saveFileDialog.ShowDialog() == true)
                {
                    UpdateStatus("Экспортируем данные...", "Blue");

                    var grouped = excelImporter.GroupByType(services);

                    excelExporter.ExportToFile(grouped, saveFileDialog.FileName);

                    UpdateStatus($"Экспорт завершен: {saveFileDialog.FileName}", "Green");

                    MessageBox.Show($"Экспорт завершен!\n\nФайл сохранен:\n{saveFileDialog.FileName}", "Успех");
                }
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}", "Red");
                MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка");
            }
        }

        private void UpdateStatus(string message, string color)
        {
            StatusText.Text = message;
            StatusText.Foreground = color switch
            {
                "Red" => System.Windows.Media.Brushes.Red,
                "Green" => System.Windows.Media.Brushes.Green,
                "Blue" => System.Windows.Media.Brushes.Blue,
                _ => System.Windows.Media.Brushes.Gray
            };
        }
        private void ImportJsonButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                openFileDialog.Filter = "JSON files (*.json)|*.json|All files (*.*)|*.*";
                openFileDialog.Title = "Выберите файл 1.json";

                if (openFileDialog.ShowDialog() == true)
                {
                    UpdateStatus("Импортируем JSON данные...", "Blue");

                    var importedServices = jsonImporter.ImportFromFile(openFileDialog.FileName);

                    dbHelper.SaveServices(importedServices);

                    currentServices = importedServices;
                    ServicesListBox.ItemsSource = null;
                    ServicesListBox.ItemsSource = currentServices;
                    ServicesListBox.DisplayMemberPath = "ToString";
                    ShowJsonData(importedServices);

                    var grouped = jsonImporter.GroupByType(importedServices);

                    string stats = $"✅ Импортировано {importedServices.Count} услуг из JSON\n\n";
                    stats += "Распределение по группам:\n";
                    foreach (var group in grouped)
                    {
                        stats += $"• {group.Key}: {group.Value.Count} услуг\n";
                        stats += $"  Мин: {group.Value.Min(s => s.Price)}₽, ";
                        stats += $"Макс: {group.Value.Max(s => s.Price)}₽, ";
                        stats += $"Сред: {group.Value.Average(s => s.Price):F2}₽\n";
                    }

                    UpdateStatus($"Импортировано {importedServices.Count} услуг из JSON", "Green");
                    MessageBox.Show(stats, "Результат импорта JSON");
                }
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}", "Red");
                MessageBox.Show($"Ошибка при импорте JSON: {ex.Message}", "Ошибка");
            }
        }

        private void ExportWordButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                // Получаем данные из БД
                var services = dbHelper.GetAllServices();

                if (services.Count == 0)
                {
                    MessageBox.Show("Сначала импортируйте данные (Excel или JSON)!", "Нет данных");
                    return;
                }

                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "Word files (*.docx)|*.docx";
                saveFileDialog.FileName = "services_report.docx";
                saveFileDialog.Title = "Сохранить отчет Word";

                if (saveFileDialog.ShowDialog() == true)
                {
                    UpdateStatus("Экспортируем в Word...", "Blue");

                    // Группируем по виду услуги
                    var grouped = jsonImporter?.GroupByType(services) ?? excelImporter.GroupByType(services);

                    // Экспортируем в Word
                    wordExporter.ExportToFile(grouped, saveFileDialog.FileName);

                    UpdateStatus($"Word отчет сохранен: {saveFileDialog.FileName}", "Green");

                    MessageBox.Show($"✅ Отчет сохранен!\n\nФайл: {saveFileDialog.FileName}\n\nСодержит {grouped.Count} страниц (по числу категорий)", "Успех");
                }
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}", "Red");
                MessageBox.Show($"Ошибка при экспорте в Word: {ex.Message}", "Ошибка");
            }
        }
    }
}