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
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace UP_TransportTask.pages
{
    /// <summary>
    /// Логика взаимодействия для StartPage.xaml
    /// </summary>
    public partial class StartPage : Page
    {
        public StartPage()
        {
            InitializeComponent();
            for (int i = 1; i <= 10; i++)
            {
                RowsCombo.Items.Add(i);
                ColsCombo.Items.Add(i);
            }
            RowsCombo.SelectedIndex = 2;
            ColsCombo.SelectedIndex = 2;
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            int rows = (int)RowsCombo.SelectedItem;
            int cols = (int)ColsCombo.SelectedItem;
            NavigationService.Navigate(new MatrixPage(rows, cols));
        }
    }
}
