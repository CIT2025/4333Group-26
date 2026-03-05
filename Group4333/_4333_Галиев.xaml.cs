using System;
using System.Linq;
using System.Windows;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace Group4333
{
    public partial class _4333_Галиев : Window
    {
        public _4333_Галиев()
        {
            InitializeComponent();
        }

        private void ImportBtn_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog()
            {
                DefaultExt = "*.xls;*.xlsx",
                Filter = "Файл Excel|*.xlsx",
                Title = "Выберите файл для импорта"
            };

            if (!(ofd.ShowDialog() == true))
                return;

            Excel.Application ObjWorkExcel = new Excel.Application();
            Excel.Workbook ObjWorkBook = ObjWorkExcel.Workbooks.Open(ofd.FileName);
            Excel.Worksheet ObjWorkSheet = (Excel.Worksheet)ObjWorkBook.Sheets[1];

            var lastCell = ObjWorkSheet.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell);
            int _columns = (int)lastCell.Column;
            int _rows = (int)lastCell.Row;

            string[,] list = new string[_rows, _columns];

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

            using (GalievContext db = new GalievContext())
            {
                for (int i = 1; i < _rows; i++)
                {
                    db.Clients.Add(new Client()
                    {
                        ClientCode = Convert.ToInt32(list[i, 0]),
                        Fio = list[i, 1],
                        Login = list[i, 2],
                        Position = list[i, 3]
                    });
                }
                db.SaveChanges();
            }
            MessageBox.Show("Данные успешно импортированы в базу данных!");
        }

        private void ExportBtn_Click(object sender, RoutedEventArgs e)
        {
            using (GalievContext db = new GalievContext())
            {
                var allClients = db.Clients.ToList();
                var categories = allClients.GroupBy(c => c.Position).ToList();

                var app = new Excel.Application();
                app.SheetsInNewWorkbook = categories.Count;
                Excel.Workbook workbook = app.Workbooks.Add(Type.Missing);

                for (int i = 0; i < categories.Count; i++)
                {
                    int startRowIndex = 1;
                    Excel.Worksheet worksheet = app.Worksheets.Item[i + 1];
                    worksheet.Name = categories[i].Key.Length > 30 ? categories[i].Key.Substring(0, 30) : categories[i].Key;

                    worksheet.Cells[1][startRowIndex] = "Код клиента";
                    worksheet.Cells[2][startRowIndex] = "ФИО";
                    worksheet.Cells[3][startRowIndex] = "Логин";
                    worksheet.Cells[4][startRowIndex] = "Должность";
                    startRowIndex++;

                    foreach (var client in categories[i])
                    {
                        worksheet.Cells[1][startRowIndex] = client.ClientCode.ToString();
                        worksheet.Cells[2][startRowIndex] = client.Fio;
                        worksheet.Cells[3][startRowIndex] = client.Login;
                        worksheet.Cells[4][startRowIndex] = client.Position;
                        startRowIndex++;
                    }
                    worksheet.Columns.AutoFit();
                }
                app.Visible = true;
            }
        }
    }
}