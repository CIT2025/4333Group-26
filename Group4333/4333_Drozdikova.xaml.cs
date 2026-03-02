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
                            Password = list[i, 3]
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
    }
}
