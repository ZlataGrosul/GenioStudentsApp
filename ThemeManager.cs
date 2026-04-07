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
        private bool _isSwitchingTheme = false;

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
                if (_isDarkTheme != value && !_isSwitchingTheme)
                {
                    _isSwitchingTheme = true;
                    _isDarkTheme = value;
                    SaveThemePreference();
                    ApplyThemeWithPageRefresh();
                    ThemeChanged?.Invoke(this, _isDarkTheme);
                    _isSwitchingTheme = false;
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

        private void ApplyThemeWithPageRefresh()
        {
            Application.Current.Dispatcher.Invoke(() =>
            {
                try
                {
                    // Получаем главное окно и текущую страницу
                    var mainWindow = Application.Current.MainWindow as MainWindow;
                    if (mainWindow == null) return;

                    // Сохраняем текущую страницу
                    var currentPage = mainWindow.MainFrame?.Content as Page;
                    string currentPageName = GetPageName(currentPage);

                    // Загружаем новую тему
                    ResourceDictionary themeDict = new ResourceDictionary();
                    themeDict.Source = new Uri(_isDarkTheme ? "Themes/DarkTheme.xaml" : "Themes/LightTheme.xaml", UriKind.Relative);

                    // Заменяем тему
                    if (Application.Current.Resources.MergedDictionaries.Count > 0)
                    {
                        var existingTheme = Application.Current.Resources.MergedDictionaries
                            .FirstOrDefault(d => d.Source?.OriginalString?.Contains("Theme") == true);
                        if (existingTheme != null)
                            Application.Current.Resources.MergedDictionaries.Remove(existingTheme);
                    }

                    Application.Current.Resources.MergedDictionaries.Insert(0, themeDict);

                    // Быстро переключаемся на временную страницу и обратно
                    if (!string.IsNullOrEmpty(currentPageName))
                    {
                        // Сохраняем тип отчета если это страница отчетов
                        string reportType = null;
                        if (currentPage is ReportsPage reportsPage)
                        {
                            // Получаем текущий тип отчета через рефлексию или публичное свойство
                            var reportTypeField = typeof(ReportsPage).GetField("currentReportType", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                            if (reportTypeField != null)
                            {
                                reportType = reportTypeField.GetValue(reportsPage)?.ToString();
                            }
                        }

                        // Переключаемся на временную пустую страницу
                        mainWindow.MainFrame.Navigate(new BlankPage());

                        // Небольшая задержка для применения стилей
                        Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.Background);

                        // Возвращаемся обратно с сохранением состояния
                        if (currentPageName == "Reports" && reportType != null)
                        {
                            mainWindow.MainFrame.Navigate(new ReportsPage(reportType));
                        }
                        else
                        {
                            mainWindow.LoadPage(currentPageName);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Theme error: {ex.Message}");
                }
            });
        }

        private string GetPageName(Page page)
        {
            if (page == null) return null;

            string pageType = page.GetType().Name;

            switch (pageType)
            {
                case "AnalyticsPage":
                    return "Analytics";
                case "ReportsPage":
                    return "Reports";
                case "OlimpPage":
                    return "Olympiads";
                case "StudentsPage":
                    return "Students";
                case "HonorBoardPage":
                    return "HonorBoard";
                case "EducationalEventsPage":
                    return "EducationalEvents";
                case "SettingsPage":
                    return "Settings";
                case "AddEditOlimpPage":
                    return "AddEditOlimp";
                case "AddEditEventPage":
                    return "AddEditEvent";
                case "AddEditEducationalEventPage":
                    return "AddEditEducationalEvent";
                default:
                    return null;
            }
        }

        public void ApplyTheme()
        {
            Application.Current.Dispatcher.Invoke(() =>
            {
                try
                {
                    ResourceDictionary themeDict = new ResourceDictionary();
                    themeDict.Source = new Uri(_isDarkTheme ? "Themes/DarkTheme.xaml" : "Themes/LightTheme.xaml", UriKind.Relative);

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

            if (element is FrameworkElement fe)
            {
                var currentStyle = fe.Style;
                fe.Style = null;
                fe.Style = currentStyle;
            }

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