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

            for (int r = 0; r < m; r++)
                ResultGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            for (int c = 0; c < n; c++)
                ResultGrid.ColumnDefinitions.Add(new ColumnDefinition
                {
                    Width = new GridLength(1, GridUnitType.Star),
                    MinWidth = 60
                });

            for (int r = 0; r < m; r++)
            {
                for (int c = 0; c < n; c++)
                {
                    var border = new Border
                    {
                        BorderBrush = Brushes.Black,
                        BorderThickness = new Thickness(0.5),
                        Child = new TextBlock
                        {
                            Text = currentResult[r, c].ToString(),
                            HorizontalAlignment = HorizontalAlignment.Center,
                            VerticalAlignment = VerticalAlignment.Center,
                            Margin = new Thickness(4)
                        }
                    };
                    Grid.SetRow(border, r);
                    Grid.SetColumn(border, c);
                    ResultGrid.Children.Add(border);
                }
            }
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

                object[,] data = new object[m, n];
                for (int r = 0; r < m; r++)
                    for (int c = 0; c < n; c++)
                        data[r, c] = currentResult[r, c];

                range = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[m, n]];
                range.Value2 = data;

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
