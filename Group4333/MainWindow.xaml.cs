using System.Windows;

namespace Group4333
{
    public partial class MainWindow : Window
    {
        public MainWindow()
            => InitializeComponent();

        private void MyBtn_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show("Исмагилов Карим Азатович\n 27.03.2006\n");
        }
    }
}