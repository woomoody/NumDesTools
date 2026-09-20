using System.Windows;
using System.Windows.Input;

namespace NumDesTools.Scanner;

public partial class SimplePasswordDialog : Window
{
    public string Password { get; private set; } = string.Empty;

    public SimplePasswordDialog(string prompt)
    {
        InitializeComponent();
        PromptText.Text = prompt;
        Loaded += (_, _) => PasswordBox.Focus();
    }

    private void OkButton_Click(object sender, RoutedEventArgs e)
    {
        Password = PasswordBox.Password;
        DialogResult = true;
        Close();
    }

    private void PasswordBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
            OkButton_Click(sender, e);
    }
}
