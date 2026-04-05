using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;

namespace GenioStudentsApp
{
    public class ThemeManager
    {
        private static ThemeManager _instance;
        private static readonly object _lock = new object();

        public event EventHandler<bool> ThemeChanged;

        private bool _isDarkTheme;
        private readonly string _themeConfigPath;

        public static ThemeManager Instance
        {
            get
            {
                if (_instance == null)
                {
                    lock (_lock)
                    {
                        if (_instance == null)
                        {
                            _instance = new ThemeManager();
                        }
                    }
                }
                return _instance;
            }
        }

        private ThemeManager()
        {
            _themeConfigPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "theme.config");
            _isDarkTheme = LoadThemePreference();
        }

        public bool IsDarkTheme
        {
            get => _isDarkTheme;
            set
            {
                if (_isDarkTheme != value)
                {
                    _isDarkTheme = value;
                    SaveThemePreference();
                    ApplyTheme();
                    ThemeChanged?.Invoke(this, _isDarkTheme);
                }
            }
        }

        private bool LoadThemePreference()
        {
            try
            {
                if (File.Exists(_themeConfigPath))
                {
                    string content = File.ReadAllText(_themeConfigPath).Trim();
                    if (bool.TryParse(content, out bool isDark))
                    {
                        return isDark;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки темы: {ex.Message}");
            }
            return true;
        }

        private void SaveThemePreference()
        {
            try
            {
                File.WriteAllText(_themeConfigPath, _isDarkTheme.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка сохранения темы: {ex.Message}");
            }
        }

        public void ApplyTheme()
        {
            Application.Current.Dispatcher.Invoke(() =>
            {
                try
                {
                    // Загружаем тему
                    ResourceDictionary themeDict = new ResourceDictionary();
                    themeDict.Source = new Uri(_isDarkTheme ? "Themes/DarkTheme.xaml" : "Themes/LightTheme.xaml", UriKind.Relative);

                    // Добавляем тему в словари (если уже есть - заменяем)
                    if (Application.Current.Resources.MergedDictionaries.Count > 0)
                    {
                        var existingTheme = Application.Current.Resources.MergedDictionaries
                            .FirstOrDefault(d => d.Source?.OriginalString?.Contains("Theme") == true);
                        if (existingTheme != null)
                            Application.Current.Resources.MergedDictionaries.Remove(existingTheme);
                    }

                    Application.Current.Resources.MergedDictionaries.Insert(0, themeDict);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Theme error: {ex.Message}");
                }
            });
        }

        private void ForceRefreshVisualTree(DependencyObject element)
        {
            if (element == null) return;

            // Принудительно обновляем стиль элемента
            if (element is FrameworkElement fe)
            {
                var currentStyle = fe.Style;
                fe.Style = null;
                fe.Style = currentStyle;
            }

            // Рекурсивно обходим всех детей
            int childrenCount = VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = VisualTreeHelper.GetChild(element, i);
                ForceRefreshVisualTree(child);
            }
        }

        public void RefreshPage(Page page)
        {
            if (page != null)
            {
                ForceRefreshVisualTree(page);

                // Обновляем все DataGrid на странице
                RefreshDataGrids(page);
            }
        }

        private void RefreshDataGrids(DependencyObject parent)
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);

                if (child is System.Windows.Controls.DataGrid dataGrid)
                {
                    var currentStyle = dataGrid.Style;
                    dataGrid.Style = null;
                    dataGrid.Style = currentStyle;

                    // Обновляем ItemsSource для перерисовки
                    var itemsSource = dataGrid.ItemsSource;
                    dataGrid.ItemsSource = null;
                    dataGrid.ItemsSource = itemsSource;
                }
                else
                {
                    RefreshDataGrids(child);
                }
            }
        }
    }
}