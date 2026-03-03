using System.Windows;

namespace Group4333
{
    public partial class MainWindow : Window
    {
        public MainWindow()
            => InitializeComponent();

        private void Show_Student(object sender, RoutedEventArgs e)
        {
            new _4333_Drozdikova().Show();
        }
    }
}