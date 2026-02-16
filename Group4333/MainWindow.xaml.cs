using System.Windows;

namespace Group4333
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }
        private void ButtonAuthor_Click(object sender, RoutedEventArgs e)
        {
            var authorWindow = new _4333_Дроздикова();
            authorWindow.ShowDialog();
        }
    }
}