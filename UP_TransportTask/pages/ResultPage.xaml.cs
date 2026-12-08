using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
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
using UP_TransportTask.services;
using Excel = Microsoft.Office.Interop.Excel;

namespace UP_TransportTask.pages
{
    /// <summary>
    /// Логика взаимодействия для ResultPage.xaml
    /// </summary>
    public partial class ResultPage : Page
    {
        private double[] _c;
        private double[,] _A;
        private string[] _signs;
        private double[] _b;
        private bool _isMax;

        public ResultPage(string result, double[] c, double[,] A, string[] signs, double[] b, bool isMax)
        {
            InitializeComponent();
            _c = c;
            _A = A;
            _signs = signs;
            _b = b;
            _isMax = isMax;
            ResultTextBlock.Text = "Ответ\n\n" + result;
        }

        private void Export_Click(object sender, RoutedEventArgs e)
        {
            var sfd = new SaveFileDialog
            {
                Filter = "Excel файл|*.xlsx",
                DefaultExt = "xlsx",
                FileName = "result.xlsx"
            };
            if (sfd.ShowDialog() != true) return;

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;

                workbook = excelApp.Workbooks.Add();
                worksheet = (Excel.Worksheet)workbook.Sheets[1];

                int row = 1;

                worksheet.Cells[row, 1] = "Целевая функция:";
                row++;

                for (int j = 0; j < _c.Length; j++)
                {
                    worksheet.Cells[row, j + 1] = _c[j];
                }
                worksheet.Cells[row, _c.Length + 1] = "→";
                worksheet.Cells[row, _c.Length + 2] = _isMax ? "max" : "min";
                row += 2;

                worksheet.Cells[row, 1] = "Ограничения:";
                row++;

                int m = _A.GetLength(0);
                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < _c.Length; j++)
                    {
                        worksheet.Cells[row, j + 1] = _A[i, j];
                    }
                    worksheet.Cells[row, _c.Length + 1] = _signs[i];
                    worksheet.Cells[row, _c.Length + 2] = _b[i];
                    row++;
                }
                row++;

                worksheet.Cells[row, 1] = "Ответ";
                row++;

                string resultText = ResultTextBlock.Text.Replace("Ответ\n\n", "").Trim();
                string[] parts = resultText.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);

                int col = 1;
                int ansVarRow = row;
                int ansValRow = row + 1;

                foreach (var part in parts)
                {
                    string p = part.Trim();
                    if (p.StartsWith("x"))
                    {
                        string[] kv = p.Split('=');
                        if (kv.Length == 2)
                        {
                            string varName = kv[0].Trim();
                            string varValue = kv[1].Trim();

                            worksheet.Cells[ansVarRow, col] = varName;
                            worksheet.Cells[ansValRow, col] = double.Parse(varValue, CultureInfo.InvariantCulture);
                            col++;
                        }
                    }
                    else if (p.StartsWith("F"))
                    {
                        string fValueStr = p.Split('=')[1].Trim();
                        worksheet.Cells[ansVarRow, col] = "F";
                        worksheet.Cells[ansValRow, col] = double.Parse(fValueStr, CultureInfo.InvariantCulture);
                    }
                }

                worksheet.Columns.AutoFit();

                workbook.SaveAs(sfd.FileName);
                workbook.Close(false);
                excelApp.Quit();

                MessageBox.Show("Файл успешно сохранен!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта: " + ex.Message);
            }
            finally
            {
                if (worksheet != null) Marshal.ReleaseComObject(worksheet);
                if (workbook != null) Marshal.ReleaseComObject(workbook);
                if (excelApp != null) Marshal.ReleaseComObject(excelApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void Back_Click(object sender, RoutedEventArgs e)
        {
            if (NavigationService.CanGoBack) NavigationService.GoBack();
        }
    }
}
