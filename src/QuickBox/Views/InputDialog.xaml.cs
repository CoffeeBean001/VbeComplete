#nullable enable
using System.Windows;
using System.Windows.Input;
using QuickBox.Services;

namespace QuickBox.Views
{
    public partial class InputDialog : Window
    {
        public string Value => ValueBox.Text;

        public InputDialog(string title, string label, string initialValue)
        {
            InitializeComponent();

            TitleText.Text = title;
            Title = title;
            LabelText.Text = label;
            ValueBox.Text = initialValue;
            ValueBox.SelectAll();

            Loaded += (_, _) =>
            {
                ValueBox.Focus();
                ValueBox.SelectAll();
            };
        }

        private void Root_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
            => DragHelper.Handle(this, e);

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                DialogResult = false;
                e.Handled = true;
            }
            else if (e.Key == Key.Enter)
            {
                DialogResult = true;
                e.Handled = true;
            }
        }

        private void Ok_Click(object sender, RoutedEventArgs e) => DialogResult = true;

        private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;
    }
}
