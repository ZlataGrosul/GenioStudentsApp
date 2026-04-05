using System.Windows;

namespace GenioStudentsApp
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            // Сначала применяем тему
            ThemeManager.Instance.ApplyTheme();

            // Затем запускаем MainWindow
            base.OnStartup(e);
        }
    }
}