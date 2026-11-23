using System;
using System.Collections.Generic;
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
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;
using UP_TransportTask.services;

namespace UP_TransportTask.pages
{
    /// <summary>
    /// Логика взаимодействия для ResultPage.xaml
    /// </summary>
    public partial class ResultPage : Page
    {
        private double[,] cost;
        private double[] supply;
        private double[] demand;
        private double[,] currentResult;

        public ResultPage(double[,] cost, double[] supply, double[] demand)
        {
            InitializeComponent();
            this.cost = cost;
            this.supply = supply;
            this.demand = demand;
            MethodCombo.Items.Add("Северо-западный угол");
            MethodCombo.Items.Add("Минимальный элемент");
            MethodCombo.SelectedIndex = 0;
        }

        private void Method_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (supply == null) return;
            if (MethodCombo.SelectedIndex == 0)
                currentResult = TransportSolver.NorthWestCorner(supply, demand);
            else
                currentResult = TransportSolver.MinElement(supply, demand, cost);
            ShowResult();
        }

        private void ShowResult()
        {
            ResultGrid.Children.Clear();
            ResultGrid.RowDefinitions.Clear();
            ResultGrid.ColumnDefinitions.Clear();

            int m = currentResult.GetLength(0);
            int n = currentResult.GetLength(1);

            for (int r = 0; r < m + 2; r++)
                ResultGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            for (int c = 0; c < n + 2; c++)
                ResultGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star), MinWidth = 60 });

            AddCell(0, 0, "");
            for (int j = 0; j < n; j++) AddCell(0, j + 1, "B" + (j + 1));
            AddCell(0, n + 1, "Запас");

            for (int i = 0; i < m; i++)
            {
                AddCell(i + 1, 0, "A" + (i + 1));
                for (int j = 0; j < n; j++)
                {
                    AddCell(i + 1, j + 1, currentResult[i, j].ToString());
                }
                AddCell(i + 1, n + 1, supply[i].ToString());
            }

            AddCell(m + 1, 0, "Потребность");
            for (int j = 0; j < n; j++)
            {
                AddCell(m + 1, j + 1, demand[j].ToString());
            }

            double totalCost = 0;
            for (int i = 0; i < m; i++)
                for (int j = 0; j < n; j++)
                    totalCost += currentResult[i, j] * cost[i, j];

            AddCell(m + 1, n + 1, totalCost.ToString(), Brushes.LightGray);
        }

        private void AddCell(int row, int col, string text, Brush background = null)
        {
            var border = new Border
            {
                BorderBrush = Brushes.Black,
                BorderThickness = new Thickness(0.5),
                Background = background,
                Child = new TextBlock
                {
                    Text = text,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(4)
                }
            };
            Grid.SetRow(border, row);
            Grid.SetColumn(border, col);
            ResultGrid.Children.Add(border);
        }

        private void Excel_Click(object sender, RoutedEventArgs e)
        {
            if (currentResult == null) return;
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
            Excel.Range range = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;

                workbook = excelApp.Workbooks.Add();
                worksheet = (Excel.Worksheet)workbook.Sheets[1];

                int m = currentResult.GetLength(0);
                int n = currentResult.GetLength(1);
                object[,] data = new object[m + 2, n + 2];

                data[0, 0] = "";
                for (int j = 0; j < n; j++) data[0, j + 1] = "B" + (j + 1);
                data[0, n + 1] = "Запас";

                for (int i = 0; i < m; i++)
                {
                    data[i + 1, 0] = "A" + (i + 1);
                    for (int j = 0; j < n; j++)
                    {
                        data[i + 1, j + 1] = currentResult[i, j];
                    }
                    data[i + 1, n + 1] = supply[i];
                }

                data[m + 1, 0] = "Потребность";
                for (int j = 0; j < n; j++)
                {
                    data[m + 1, j + 1] = demand[j];
                }

                double totalCost = 0;
                for (int i = 0; i < m; i++)
                    for (int j = 0; j < n; j++)
                        totalCost += currentResult[i, j] * cost[i, j];

                data[m + 1, n + 1] = totalCost;

                range = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[m + 2, n + 2]];
                range.Value2 = data;

                Excel.Range totalCell = worksheet.Cells[m + 2, n + 2];
                totalCell.Interior.Color = Excel.XlRgbColor.rgbLightGray;
                totalCell.Font.Bold = true;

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
                if (range != null) Marshal.ReleaseComObject(range);
                if (worksheet != null) Marshal.ReleaseComObject(worksheet);
                if (workbook != null) Marshal.ReleaseComObject(workbook);
                if (excelApp != null) Marshal.ReleaseComObject(excelApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void Back_Click(object sender, RoutedEventArgs e)
        {
            if (NavigationService.CanGoBack)
                NavigationService.GoBack();
        }
    }
}
