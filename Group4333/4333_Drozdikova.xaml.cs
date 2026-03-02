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
    }

}
