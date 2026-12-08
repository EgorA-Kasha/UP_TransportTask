using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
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
using UP_TransportTask.services;

namespace UP_TransportTask.pages
{
    /// <summary>
    /// Логика взаимодействия для MatrixPage.xaml
    /// </summary>
    public partial class MatrixPage : Page
    {
        private int n, m;
        private List<TextBox> objBoxes;
        private List<List<TextBox>> constraintCoeffBoxes;
        private List<ComboBox> signBoxes;
        private List<TextBox> rhsBoxes;
        private ComboBox goalCombo;

        public MatrixPage(int n, int m)
        {
            InitializeComponent();
            this.n = n;
            this.m = m;
            BuildUI();
        }

        private void BuildUI()
        {
            InputStackPanel.Children.Add(new TextBlock { Text = "Целевая функция:", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 0, 0, 10) });
            var objPanel = new WrapPanel { Margin = new Thickness(0, 0, 0, 20) };
            objBoxes = new List<TextBox>();
            for (int j = 0; j < n; j++)
            {
                var tb = new TextBox { Width = 40, Text = "0", Margin = new Thickness(2), TextAlignment = TextAlignment.Center };
                objBoxes.Add(tb);
                objPanel.Children.Add(tb);
                objPanel.Children.Add(new TextBlock { Text = $"x{j + 1}", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 5, 0) });
                if (j < n - 1) objPanel.Children.Add(new TextBlock { Text = "+", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 2, 0) });
            }
            objPanel.Children.Add(new TextBlock { Text = "→", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 10, 0) });
            goalCombo = new ComboBox { Width = 60 };
            goalCombo.Items.Add("min");
            goalCombo.Items.Add("max");
            goalCombo.SelectedIndex = 1;
            objPanel.Children.Add(goalCombo);
            InputStackPanel.Children.Add(objPanel);

            InputStackPanel.Children.Add(new TextBlock { Text = "Ограничения:", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 0, 0, 10) });

            constraintCoeffBoxes = new List<List<TextBox>>();
            signBoxes = new List<ComboBox>();
            rhsBoxes = new List<TextBox>();

            for (int i = 0; i < m; i++)
            {
                var rowPanel = new WrapPanel { Margin = new Thickness(0, 0, 0, 10) };
                var rowBoxes = new List<TextBox>();
                for (int j = 0; j < n; j++)
                {
                    var tb = new TextBox { Width = 40, Text = "0", Margin = new Thickness(2), TextAlignment = TextAlignment.Center };
                    rowBoxes.Add(tb);
                    rowPanel.Children.Add(tb);
                    rowPanel.Children.Add(new TextBlock { Text = $"x{j + 1}", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 5, 0) });
                    if (j < n - 1) rowPanel.Children.Add(new TextBlock { Text = "+", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 2, 0) });
                }
                var signCombo = new ComboBox { Width = 60, Margin = new Thickness(5, 0, 5, 0) };
                signCombo.Items.Add("<=");
                signCombo.Items.Add(">=");
                signCombo.Items.Add("=");
                signCombo.SelectedIndex = 0;
                rowPanel.Children.Add(signCombo);
                signBoxes.Add(signCombo);

                var rhsBox = new TextBox { Width = 40, Text = "0", Margin = new Thickness(2), TextAlignment = TextAlignment.Center };
                rhsBoxes.Add(rhsBox);
                rowPanel.Children.Add(rhsBox);

                constraintCoeffBoxes.Add(rowBoxes);
                InputStackPanel.Children.Add(rowPanel);
            }

            string nonNeg = "";
            for (int j = 0; j < n; j++) nonNeg += $"x{j + 1}" + (j < n - 1 ? ", " : "");
            InputStackPanel.Children.Add(new TextBlock { Text = nonNeg + " ≥ 0", FontWeight = FontWeights.Bold, Margin = new Thickness(0, 10, 0, 0) });
        }

        private void Clear_Click(object sender, RoutedEventArgs e)
        {
            for (int j = 0; j < n; j++) objBoxes[j].Text = "";
            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++) constraintCoeffBoxes[i][j].Text = "";
                rhsBoxes[i].Text = "";
            }
        }

        private void Solve_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double[] c = new double[n];
                for (int j = 0; j < n; j++) c[j] = double.Parse(objBoxes[j].Text);

                double[,] A = new double[m, n];
                string[] signs = new string[m];
                double[] b = new double[m];

                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                        A[i, j] = double.Parse(constraintCoeffBoxes[i][j].Text);
                    signs[i] = signBoxes[i].SelectedItem.ToString();
                    b[i] = double.Parse(rhsBoxes[i].Text);
                }

                bool isMax = goalCombo.SelectedIndex == 1;
                string result = SimplexSolver.Solve(c, A, signs, b, isMax);

                NavigationService.Navigate(new ResultPage(result, c, A, signs, b, isMax));
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка ввода: " + ex.Message);
            }
        }

        private void Import_Click(object sender, RoutedEventArgs e)
        {
            var ofd = new OpenFileDialog { Filter = "Excel файл|*.xlsx;*.xls", Title = "Выберите файл" };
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

                object firstVal = worksheet.Cells[1, 1].Value2;
                if (firstVal == null || firstVal is string)
                {
                    rowOffset = 1;
                    colOffset = 1;
                }

                for (int j = 0; j < n; j++)
                {
                    var val = worksheet.Cells[1 + rowOffset, j + 1 + colOffset].Value2;
                    objBoxes[j].Text = val?.ToString() ?? "0";
                }

                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                    {
                        var val = worksheet.Cells[i + 2 + rowOffset, j + 1 + colOffset].Value2;
                        constraintCoeffBoxes[i][j].Text = val?.ToString() ?? "0";
                    }

                    var possibleSign = worksheet.Cells[i + 2 + rowOffset, n + 1 + colOffset].Value2?.ToString();
                    if (possibleSign == "<=" || possibleSign == ">=" || possibleSign == "=")
                    {
                        signBoxes[i].SelectedItem = possibleSign;
                        var rhsVal = worksheet.Cells[i + 2 + rowOffset, n + 2 + colOffset].Value2;
                        rhsBoxes[i].Text = rhsVal?.ToString() ?? "0";
                    }
                    else
                    {
                        signBoxes[i].SelectedIndex = 0;
                        var rhsVal = worksheet.Cells[i + 2 + rowOffset, n + 1 + colOffset].Value2;
                        rhsBoxes[i].Text = rhsVal?.ToString() ?? "0";
                    }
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

        private void Back_Click(object sender, RoutedEventArgs e)
        {
            if (NavigationService.CanGoBack) NavigationService.GoBack();
        }
    }
}
