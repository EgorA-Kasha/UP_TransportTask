using Microsoft.Win32;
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
using Excel = Microsoft.Office.Interop.Excel;

namespace UP_TransportTask.pages
{
    /// <summary>
    /// Логика взаимодействия для MatrixPage.xaml
    /// </summary>
    public partial class MatrixPage : Page
    {
        private int rows, cols;
        private TextBox[,] costBoxes;
        private TextBox[] supplyBoxes;
        private TextBox[] demandBoxes;

        public MatrixPage(int rows, int cols)
        {
            InitializeComponent();
            this.rows = rows;
            this.cols = cols;
            costBoxes = new TextBox[rows, cols];
            supplyBoxes = new TextBox[rows];
            demandBoxes = new TextBox[cols];
            BuildGrid();
        }

        private void BuildGrid()
        {
            for (int r = 0; r <= rows + 1; r++)
                InputGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            for (int c = 0; c <= cols + 1; c++)
                InputGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star), MinWidth = 60 });

            for (int j = 0; j < cols; j++)
                AddLabel(0, j + 1, "B" + (j + 1));
            for (int i = 0; i < rows; i++)
                AddLabel(i + 1, 0, "A" + (i + 1));
            AddLabel(0, cols + 1, "Запас");
            AddLabel(rows + 1, 0, "Потребность");

            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    var tb = MakeBox();
                    Grid.SetRow(tb, i + 1);
                    Grid.SetColumn(tb, j + 1);
                    InputGrid.Children.Add(tb);
                    costBoxes[i, j] = tb;
                }
                var sup = MakeBox();
                Grid.SetRow(sup, i + 1);
                Grid.SetColumn(sup, cols + 1);
                InputGrid.Children.Add(sup);
                supplyBoxes[i] = sup;
            }

            for (int j = 0; j < cols; j++)
            {
                var dem = MakeBox();
                Grid.SetRow(dem, rows + 1);
                Grid.SetColumn(dem, j + 1);
                InputGrid.Children.Add(dem);
                demandBoxes[j] = dem;
            }
        }

        private TextBox MakeBox()
        {
            return new TextBox
            {
                Text = "",
                Margin = new Thickness(2),
                MinWidth = 60,
                TextAlignment = TextAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center
            };
        }

        private void AddLabel(int r, int c, string text)
        {
            var lbl = new TextBlock
            {
                Text = text,
                Margin = new Thickness(2),
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetRow(lbl, r);
            Grid.SetColumn(lbl, c);
            InputGrid.Children.Add(lbl);
        }

        private double Parse(TextBox tb)
        {
            return string.IsNullOrWhiteSpace(tb.Text) ? 0 : double.Parse(tb.Text);
        }

        private void Import_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog
            {
                Filter = "Excel файл|*.xlsx;*.xls",
                Title = "Выберите файл для импорта"
            };
            if (ofd.ShowDialog() != true) return;

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;

                workbook = excelApp.Workbooks.Open(ofd.FileName);
                worksheet = (Excel.Worksheet)workbook.Sheets[1];

                int rowOffset = 0;
                int colOffset = 0;

                Excel.Range firstCell = worksheet.Cells[1, 1];
                object firstVal = firstCell.Value2;

                if (firstVal == null || firstVal is string)
                {
                    rowOffset = 1;
                    colOffset = 1;
                }

                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                    {
                        var val = worksheet.Cells[i + 1 + rowOffset, j + 1 + colOffset].Value2;
                        costBoxes[i, j].Text = val?.ToString() ?? "";
                    }
                    var supVal = worksheet.Cells[i + 1 + rowOffset, cols + 1 + colOffset].Value2;
                    supplyBoxes[i].Text = supVal?.ToString() ?? "";
                }

                for (int j = 0; j < cols; j++)
                {
                    var demVal = worksheet.Cells[rows + 1 + rowOffset, j + 1 + colOffset].Value2;
                    demandBoxes[j].Text = demVal?.ToString() ?? "";
                }

                workbook.Close(false);
                excelApp.Quit();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка импорта: " + ex.Message);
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

        private void Clear_Click(object sender, RoutedEventArgs e)
        {
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                    costBoxes[i, j].Text = "";
                supplyBoxes[i].Text = "";
            }
            for (int j = 0; j < cols; j++)
                demandBoxes[j].Text = "";
        }

        private void Calc_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double[,] cost = new double[rows, cols];
                double[] supply = new double[rows];
                double[] demand = new double[cols];

                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                        cost[i, j] = Parse(costBoxes[i, j]);
                    supply[i] = Parse(supplyBoxes[i]);
                }
                for (int j = 0; j < cols; j++)
                    demand[j] = Parse(demandBoxes[j]);

                double sumSupply = 0;
                foreach (var s in supply) sumSupply += s;
                double sumDemand = 0;
                foreach (var d in demand) sumDemand += d;

                if (sumSupply == 0 && sumDemand == 0)
                {
                    MessageBox.Show("Введите данные");
                    return;
                }

                if (sumSupply > sumDemand)
                {
                    double diff = sumSupply - sumDemand;
                    double[,] newCost = new double[rows, cols + 1];
                    for (int i = 0; i < rows; i++)
                        for (int j = 0; j < cols; j++)
                            newCost[i, j] = cost[i, j];

                    double[] newDemand = new double[cols + 1];
                    Array.Copy(demand, newDemand, cols);
                    newDemand[cols] = diff;

                    cost = newCost;
                    demand = newDemand;
                }
                else if (sumDemand > sumSupply)
                {
                    double diff = sumDemand - sumSupply;
                    double[,] newCost = new double[rows + 1, cols];
                    for (int i = 0; i < rows; i++)
                        for (int j = 0; j < cols; j++)
                            newCost[i, j] = cost[i, j];

                    double[] newSupply = new double[rows + 1];
                    Array.Copy(supply, newSupply, rows);
                    newSupply[rows] = diff;

                    cost = newCost;
                    supply = newSupply;
                }

                NavigationService.Navigate(new ResultPage(cost, supply, demand));
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка ввода: " + ex.Message);
            }
        }

        private void Back_Click(object sender, RoutedEventArgs e)
        {
            if (NavigationService.CanGoBack)
                NavigationService.GoBack();
        }
    }
}
