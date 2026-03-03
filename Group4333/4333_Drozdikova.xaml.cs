using Group4333.Models;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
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
using System.Windows.Shapes;
using System.Security.Cryptography;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using System.Text.RegularExpressions;
using System.Text.Json.Serialization;
using System.Text.Json;
using System.IO;



namespace Group4333
{
    /// <summary>
    /// Логика взаимодействия для _4333_Drozdikova.xaml
    /// </summary>
    public partial class _4333_Drozdikova : Window
    {
        public _4333_Drozdikova()
        {
            InitializeComponent();
        }

        private string HashPassword(string password)
        {
            using (SHA256 sha256Hash = SHA256.Create())
            {
                // Преобразуем строку в байты
                byte[] bytes = sha256Hash.ComputeHash(Encoding.UTF8.GetBytes(password));

                // Конвертируем байты в строку
                StringBuilder builder = new StringBuilder();
                for (int i = 0; i < bytes.Length; i++)
                {
                    builder.Append(bytes[i].ToString("x2"));
                }
                return builder.ToString();
            }
        }

        private void Import_Button(object sender, RoutedEventArgs e)
        {
            // Получение файла
            OpenFileDialog ofd = new OpenFileDialog()
            {
                DefaultExt = "*.xls;*.xlsx",
                Filter = "файл Excel (5.xlsx)|*.xlsx",
                Title = "Выберите файл базы данных"
            };

            if (!(ofd.ShowDialog() == true))
                return;

            string[,] list;

            // Получение данных из файла
            Excel.Application ObjWorkExcel = new Excel.Application();
            Excel.Workbook ObjWorkBook = ObjWorkExcel.Workbooks.Open(ofd.FileName);
            Excel.Worksheet ObjWorkSheet = (Excel.Worksheet)ObjWorkBook.Sheets[1];

            var lastCell = ObjWorkSheet.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell);
            int _columns = (int)lastCell.Column;
            int _rows = (int)lastCell.Row;

            list = new string[_rows, _columns];

            for (int j = 0; j < _columns; j++)
            {
                for (int i = 0; i < _rows; i++)
                {
                    list[i, j] = ObjWorkSheet.Cells[i + 1, j + 1].Text;
                }
            }
            ObjWorkBook.Close(false, Type.Missing, Type.Missing);
            ObjWorkExcel.Quit();
            GC.Collect();

            // Работа с БД
            try
            {
                using (var db = new IsrpoLaba3DbContext())
                {
                    for (int i = 1; i < _rows; i++)
                    {
                        //Загружаем данные
                        db.Users.Add(new User()
                        {
                            Role = list[i, 0],
                            FullName = list[i, 1],
                            Login = list[i, 2],
                            Password = HashPassword(list[i, 3])
                        });
                    }
                    db.SaveChanges();
                    var users = db.Users.ToList();
                    MessageBox.Show($"База данных подключена! Загружено пользователей: {users.Count}");
                }
            }
            catch (System.Exception ex)
            {
                MessageBox.Show($"Ошибка подключения к БД: {ex.Message}");
            }
        }

        private void Export_Button(object sender, RoutedEventArgs e)
        {
            try
            {
                using (var db = new IsrpoLaba3DbContext())
                {
                    var users = db.Users.ToList();
                    // Группируем по ролям
                    var usersCategories = users.GroupBy(s => s.Role.Trim()).ToList();

                    // Создаем Excel
                    var app = new Excel.Application();
                    app.SheetsInNewWorkbook = usersCategories.Count;
                    Excel.Workbook workbook = app.Workbooks.Add(Type.Missing);

                    for (int i = 0; i < usersCategories.Count; i++)
                    {
                        int startRowIndex = 1;
                        var currentGroup = usersCategories[i]; // Текущая группа
                        Excel.Worksheet worksheet = app.Worksheets.Item[i + 1];

                        string roleName = currentGroup.Key.Trim();
                        worksheet.Name = roleName;

                        // Заголовок
                        Excel.Range headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[1, 2]];
                        headerRange.Merge();
                        headerRange.Value = $"Роль: {roleName}";
                        headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                        headerRange.Font.Bold = true;
                        headerRange.Font.Size = 12;
                        startRowIndex++;

                        // Заголовки колонок
                        worksheet.Cells[startRowIndex, 1] = "Логин";
                        worksheet.Cells[startRowIndex, 2] = "Пароль";
                        startRowIndex++;

                        foreach (User user in currentGroup)
                        {
                            worksheet.Cells[startRowIndex, 1] = user.Login?.Trim();
                            worksheet.Cells[startRowIndex, 2] = user.Password?.Trim();
                            startRowIndex++;
                        }

                        // Формула подсчета количества пользователей
                        worksheet.Cells[startRowIndex, 1].Formula = $"=ЧСТРОК(A3:A{startRowIndex - 1})";
                        worksheet.Cells[startRowIndex, 1].Font.Bold = true;

                        // Автоподбор ширины колонок
                        worksheet.Columns.AutoFit();
                    }

                    app.Visible = true; // Показываем Excel
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}\n\nДетали: {ex.InnerException?.Message}");
            }
        }


        private void ExportToWord_Button(object sender, RoutedEventArgs e)
        {
            try
            {
                using (var db = new IsrpoLaba3DbContext())
                {
                    var users = db.Users.ToList();
                    // Группируем по ролям
                    var usersCategories = users.GroupBy(s => s.Role.Trim()).ToList();

                    // Создаем Word приложение
                    var app = new Word.Application();
                    Word.Document document = app.Documents.Add();
                    app.Visible = true;

                    foreach (var group in usersCategories)
                    {
                        string roleName = group.Key.Trim();

                        // Заголовок роли
                        Word.Paragraph roleParagraph = document.Paragraphs.Add();
                        Word.Range roleRange = roleParagraph.Range;
                        roleRange.Text = $"Роль: {roleName}";
                        roleRange.Font.Bold = 1;
                        roleRange.Font.Size = 14;
                        roleRange.InsertParagraphAfter();

                        Word.Paragraph tableParagraph = document.Paragraphs.Add();
                        Word.Range tableRange = tableParagraph.Range;
                        Word.Table usersTable = document.Tables.Add(tableRange, group.Count() + 1, 2);

                        // Оформление таблицы
                        usersTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                        usersTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                        usersTable.Range.Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                        // Заголовки колонок
                        Word.Range cellRange = usersTable.Cell(1, 1).Range;
                        cellRange.Text = "Логин";
                        cellRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        cellRange.Font.Bold = 1;

                        cellRange = usersTable.Cell(1, 2).Range;
                        cellRange.Text = "Пароль";
                        cellRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        cellRange.Font.Bold = 1;

                        // Заполнение данными
                        int rowIndex = 2; 
                        foreach (User user in group)
                        {
                            // Логин
                            cellRange = usersTable.Cell(rowIndex, 1).Range;
                            cellRange.Text = user.Login?.Trim() ?? "";
                            cellRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                            // Пароль
                            cellRange = usersTable.Cell(rowIndex, 2).Range;
                            cellRange.Text = user.Password?.Trim() ?? "";
                            cellRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                            rowIndex++;
                        }

                        document.Words.Last.InsertParagraphAfter();
                        Word.Paragraph countParagraph = document.Paragraphs.Add();
                        Word.Range countRange = countParagraph.Range;
                        countRange.Text = $"Количество пользователей: {group.Count()}";
                        countRange.Font.Color = Word.WdColor.wdColorDarkRed;
                        countRange.Font.Bold = 1;
                        countRange.InsertParagraphAfter();

                        if (!group.Key.Equals(usersCategories.Last().Key))
                        {
                            document.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);
                        }
                    }

                    Microsoft.Win32.SaveFileDialog saveFileDialog = new Microsoft.Win32.SaveFileDialog();
                    saveFileDialog.Filter = "Word документ|*.docx";
                    saveFileDialog.DefaultExt = "docx";
                    saveFileDialog.FileName = $"Пользователи_{DateTime.Now:yyyyMMdd_HHmmss}";

                    if (saveFileDialog.ShowDialog() == true)
                    {
                        document.SaveAs2(saveFileDialog.FileName);
                        MessageBox.Show($"Документ сохранен:\n{saveFileDialog.FileName}");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте в Word: {ex.Message}");
            }
        }

        private void Import_JSON_Button(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog()
            {
                DefaultExt = "*.json",
                Filter = "JSON файл|*.json",
                Title = "Выберите JSON файл с данными"
            };

            if (!(ofd.ShowDialog() == true))
                return;

            try
            {
                string jsonContent = File.ReadAllText(ofd.FileName);
                var usersFromJson = JsonSerializer.Deserialize<List<UserJson>>(jsonContent);

                using (var db = new IsrpoLaba3DbContext())
                {
                    foreach (var userJson in usersFromJson)
                    {
                        db.Users.Add(new User()
                        {
                            Role = userJson.Role?.Trim() ?? "",
                            FullName = userJson.FullName?.Trim() ?? "",
                            Login = userJson.Login?.Trim() ?? "",
                            Password = HashPassword(userJson.Password?.Trim() ?? "")
                        });
                    }

                    db.SaveChanges();
                    MessageBox.Show($"Успешно импортировано {usersFromJson.Count} пользователей из JSON");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}");
            }
        }

        //  десериализации JSON
        public class UserJson
        {
            [JsonPropertyName("role")]
            public string Role { get; set; } = string.Empty;

            [JsonPropertyName("fullName")]
            public string FullName { get; set; } = string.Empty;

            [JsonPropertyName("login")]
            public string Login { get; set; } = string.Empty;

            [JsonPropertyName("password")]
            public string Password { get; set; } = string.Empty;
        }
    }

}
