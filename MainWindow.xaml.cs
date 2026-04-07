using System;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace GenioStudentsApp
{
    public partial class MainWindow : Window
    {
        private bool isMenuCollapsed = false;
        private readonly double expandedWidth = 199;
        private readonly double collapsedWidth = 100;

        public MainWindow()
        {
            InitializeComponent();
            Loaded += MainWindow_Loaded;

            // Подписываемся на изменение темы
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            // Обновляем иконку темы
            UpdateThemeIcon(isDarkTheme);

            // Обновляем логотип при смене темы
            UpdateLogo();

            // Обновляем текущую страницу
            if (MainFrame.Content is Page currentPage)
            {
                ThemeManager.Instance.RefreshPage(currentPage);
            }
        }

        public void UpdateThemeIcon(bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                if (ThemeIcon != null)
                {
                    if (isDarkTheme)
                    {
                        ThemeIcon.Source = new BitmapImage(new Uri("/Images/iconsMenu/moon.png", UriKind.Relative));
                        ThemeToggleBtn.ToolTip = "Светлая тема";
                    }
                    else
                    {
                        ThemeIcon.Source = new BitmapImage(new Uri("/Images/iconsMenu/sun.png", UriKind.Relative));
                        ThemeToggleBtn.ToolTip = "Темная тема";
                    }

                    ThemeIcon.Width = 24;
                    ThemeIcon.Height = 24;
                    ThemeIcon.Stretch = Stretch.Uniform;
                }
            });
        }

        // Метод для обновления логотипа в зависимости от темы и состояния меню
        private void UpdateLogo()
        {
            Dispatcher.Invoke(() =>
            {
                if (LogoImage == null) return;

                if (isMenuCollapsed)
                {
                    // При свернутом меню всегда показываем короткую версию
                    LogoImage.Source = new BitmapImage(new Uri("/Images/logoGenioShort.png", UriKind.Relative));
                }
                else
                {
                    // При развернутом меню выбираем в зависимости от темы
                    if (ThemeManager.Instance.IsDarkTheme)
                    {
                        LogoImage.Source = new BitmapImage(new Uri("/Images/logoGenio.png", UriKind.Relative));
                    }
                    else
                    {
                        LogoImage.Source = new BitmapImage(new Uri("/Images/logoGenioLight.png", UriKind.Relative));
                    }
                }
            });
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            SubscribeMenuEvents();
            LoadPage("Analytics");
            UpdateThemeIcon(ThemeManager.Instance.IsDarkTheme);
            UpdateButtonsLayout();
            CenterLogo();
            UpdateLogo(); // Устанавливаем правильный логотип при загрузке
        }

        private void SubscribeMenuEvents()
        {
            AnalyticsBtn.Checked += MenuButton_Checked;
            ReportsBtn.Checked += MenuButton_Checked;
            OlympiadsBtn.Checked += MenuButton_Checked;
            HonorBoardBtn.Checked += MenuButton_Checked;
            EducationalEventsBtn.Checked += MenuButton_Checked;
            SettingsBtn.Checked += MenuButton_Checked;
        }

        private void UnsubscribeMenuEvents()
        {
            AnalyticsBtn.Checked -= MenuButton_Checked;
            ReportsBtn.Checked -= MenuButton_Checked;
            OlympiadsBtn.Checked -= MenuButton_Checked;
            HonorBoardBtn.Checked -= MenuButton_Checked;
            EducationalEventsBtn.Checked -= MenuButton_Checked;
            SettingsBtn.Checked -= MenuButton_Checked;
        }

        private void MenuButton_Checked(object sender, RoutedEventArgs e)
        {
            RadioButton button = sender as RadioButton;
            if (button == null) return;
            if (!button.IsChecked.HasValue) return;
            if (!button.IsChecked.Value) return;

            if (button.Name == "AnalyticsBtn")
            {
                NavigateToPage("Analytics");
            }
            else if (button.Name == "ReportsBtn")
            {
                NavigateToPage("Reports");
            }
            else if (button.Name == "OlympiadsBtn")
            {
                NavigateToPage("Olympiads");
            }
            else if (button.Name == "HonorBoardBtn")
            {
                NavigateToPage("HonorBoard");
            }
            else if (button.Name == "EducationalEventsBtn")
            {
                NavigateToPage("EducationalEvents");
            }
            else if (button.Name == "SettingsBtn")
            {
                NavigateToPage("Settings");
            }
        }

        private void NavigateToPage(string pageName)
        {
            UnsubscribeMenuEvents();

            try
            {
                if (pageName == "AddEditOlimp" || pageName == "AddEditStud" || pageName == "AddEditStudEdit" ||
                    pageName == "AddEditEvent" || pageName == "AddEditEducationalEvent")
                {
                    LockMenu(true);
                }
                else
                {
                    LockMenu(false);
                }

                AnalyticsBtn.IsChecked = (pageName == "Analytics");
                ReportsBtn.IsChecked = (pageName == "Reports");
                OlympiadsBtn.IsChecked = (pageName == "Olympiads" || pageName == "Students");
                HonorBoardBtn.IsChecked = (pageName == "HonorBoard");
                EducationalEventsBtn.IsChecked = (pageName == "EducationalEvents");
                SettingsBtn.IsChecked = (pageName == "Settings");
            }
            finally
            {
                SubscribeMenuEvents();
            }

            if (pageName == "Analytics")
            {
                try
                {
                    MainFrame.Navigate(new AnalyticsPage());
                }
                catch (Exception ex1)
                {
                    CustomMessageBox.Show("Ошибка загрузки страницы Аналитика: " + ex1.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
            else if (pageName == "Reports")
            {
                if (!(MainFrame.Content is ReportsPage))
                {
                    MainFrame.Navigate(new ReportsPage("Olympiad"));
                }
            }
            else if (pageName == "Olympiads")
            {
                MainFrame.Navigate(new OlimpPage());
            }
            else if (pageName == "Students")
            {
                MainFrame.Navigate(new StudentsPage());
            }
            else if (pageName == "HonorBoard")
            {
                try
                {
                    MainFrame.Navigate(new HonorBoardPage());
                }
                catch (Exception ex2)
                {
                    CustomMessageBox.Show("Ошибка загрузки страницы Доска почета: " + ex2.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
            else if (pageName == "EducationalEvents")
            {
                try
                {
                    MainFrame.Navigate(new EducationalEventsPage());
                }
                catch (Exception ex3)
                {
                    CustomMessageBox.Show("Ошибка загрузки страницы Воспитательные работы: " + ex3.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
            else if (pageName == "Settings")
            {
                try
                {
                    MainFrame.Navigate(new SettingsPage());
                }
                catch (Exception ex4)
                {
                    CustomMessageBox.Show("Ошибка загрузки страницы Настройки: " + ex4.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
            else if (pageName == "AddEditOlimp" || pageName == "AddEditEvent")
            {
                MainFrame.Navigate(new AddEditOlimpPage());
            }
            else if (pageName == "AddEditEducationalEvent")
            {
                MainFrame.Navigate(new AddEditEducationalEventPage());
            }
        }

        public void LoadPage(string pageName)
        {
            NavigateToPage(pageName);
        }

        public void UpdateActiveMenuButton(string pageName)
        {
            UnsubscribeMenuEvents();

            try
            {
                AnalyticsBtn.IsChecked = (pageName == "Analytics");
                ReportsBtn.IsChecked = (pageName == "Reports");
                OlympiadsBtn.IsChecked = (pageName == "Olympiads" || pageName == "Students");
                HonorBoardBtn.IsChecked = (pageName == "HonorBoard");
                EducationalEventsBtn.IsChecked = (pageName == "EducationalEvents");
                SettingsBtn.IsChecked = (pageName == "Settings");
            }
            finally
            {
                SubscribeMenuEvents();
            }
        }

        public void LockMenu(bool isLocked)
        {
            AnalyticsBtn.IsEnabled = !isLocked;
            ReportsBtn.IsEnabled = !isLocked;
            OlympiadsBtn.IsEnabled = !isLocked;
            HonorBoardBtn.IsEnabled = !isLocked;
            EducationalEventsBtn.IsEnabled = !isLocked;
            SettingsBtn.IsEnabled = !isLocked;
            HelpBtn.IsEnabled = !isLocked;
            CollapseBtn.IsEnabled = !isLocked;
            ThemeToggleBtn.IsEnabled = !isLocked;
        }

        private void HelpButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string helpPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "help", "help.chm");

                if (File.Exists(helpPath))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = helpPath,
                        UseShellExecute = true
                    });
                }
                else
                {
                    CustomMessageBox.Show("Файл справки не найден.",
                        "Справка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка открытия справки: " + ex.Message,
                    "Ошибка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ThemeToggleBtn_Click(object sender, RoutedEventArgs e)
        {
            ThemeManager.Instance.IsDarkTheme = !ThemeManager.Instance.IsDarkTheme;
        }

        private void CollapseBtn_Click(object sender, RoutedEventArgs e)
        {
            ToggleMenuCollapse();
        }

        private void UpdateButtonsLayout()
        {
            if (ButtonsContainer == null) return;

            if (isMenuCollapsed)
            {
                ButtonsContainer.Orientation = Orientation.Vertical;
                ButtonsContainer.HorizontalAlignment = HorizontalAlignment.Center;

                ThemeToggleBtn.Margin = new Thickness(0, 0, 0, 15);
                ThemeIcon.Margin = new Thickness(0, 7, 0, 0);
                HelpBtn.Margin = new Thickness(0, 0, 0, 15);
                CollapseBtn.Margin = new Thickness(0, 0, 0, 0);
            }
            else
            {
                ButtonsContainer.Orientation = Orientation.Horizontal;
                ButtonsContainer.HorizontalAlignment = HorizontalAlignment.Center;

                ThemeToggleBtn.Margin = new Thickness(0, 0, 15, 0);
                HelpBtn.Margin = new Thickness(0, 0, 15, 0);
                CollapseBtn.Margin = new Thickness(0, 0, 0, 0);
            }
        }

        private void CenterLogo()
        {
            if (LogoBorder == null) return;

            LogoBorder.SizeChanged -= LogoBorder_SizeChanged;
            LogoBorder.SizeChanged += LogoBorder_SizeChanged;
            UpdateLogoPosition();
        }

        private void LogoBorder_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            UpdateLogoPosition();
        }

        private void UpdateLogoPosition()
        {
            if (LogoBorder == null || LogoInnerBorder == null || LogoImage == null) return;

            if (isMenuCollapsed)
            {
                LogoInnerBorder.Width = 70;
                LogoInnerBorder.Height = 70;
                LogoInnerBorder.HorizontalAlignment = HorizontalAlignment.Center;
                LogoInnerBorder.VerticalAlignment = VerticalAlignment.Center;

                LogoImage.HorizontalAlignment = HorizontalAlignment.Center;
                LogoImage.VerticalAlignment = VerticalAlignment.Center;
                LogoImage.Width = 40;
                LogoImage.Height = 40;
                LogoImage.Margin = new Thickness(0);
            }
            else
            {
                // Развернутое меню - растягиваем контейнер
                LogoInnerBorder.Width = double.NaN;
                LogoInnerBorder.Height = double.NaN;
                LogoInnerBorder.HorizontalAlignment = HorizontalAlignment.Stretch;
                LogoInnerBorder.VerticalAlignment = VerticalAlignment.Stretch;

                // Логотип всегда по центру
                LogoImage.HorizontalAlignment = HorizontalAlignment.Center;
                LogoImage.VerticalAlignment = VerticalAlignment.Center;
                LogoImage.Width = double.NaN;
                LogoImage.Height = 50;
                LogoImage.Margin = new Thickness(0);
            }
        }

        private void ToggleMenuCollapse()
        {
            isMenuCollapsed = !isMenuCollapsed;

            MenuColumn.Width = new GridLength(isMenuCollapsed ? collapsedWidth : expandedWidth);

            // Обновляем логотип при сворачивании/разворачивании
            UpdateLogo();
            UpdateLogoPosition();

            foreach (object child in MenuStackPanel.Children)
            {
                RadioButton rb = child as RadioButton;
                if (rb != null)
                {
                    if (isMenuCollapsed)
                    {
                        rb.Content = "";
                        rb.ToolTip = GetButtonToolTip(rb.Name);
                        rb.HorizontalContentAlignment = HorizontalAlignment.Center;
                        rb.Padding = new Thickness(0);
                        rb.Margin = new Thickness(0, 0, 0, 5);
                    }
                    else
                    {
                        rb.Content = GetButtonContent(rb.Name);
                        rb.ToolTip = null;
                        rb.HorizontalContentAlignment = HorizontalAlignment.Left;
                        rb.Margin = new Thickness(0, 0, 0, 5);
                    }
                }
            }

            UpdateButtonsLayout();

            if (CollapseIcon != null)
            {
                CollapseIcon.RenderTransformOrigin = new Point(0.5, 0.5);
                CollapseIcon.RenderTransform = new ScaleTransform
                {
                    ScaleX = isMenuCollapsed ? -1 : 1
                };

                if (isMenuCollapsed)
                {
                    CollapseBtn.ToolTip = "Развернуть меню";
                }
                else
                {
                    CollapseBtn.ToolTip = "Свернуть меню";
                }
            }
        }

        private string GetButtonContent(string btnName)
        {
            if (btnName == "AnalyticsBtn") return "Аналитика";
            if (btnName == "ReportsBtn") return "Отчеты";
            if (btnName == "OlympiadsBtn") return "Олимпиады";
            if (btnName == "HonorBoardBtn") return "Доска почета";
            if (btnName == "EducationalEventsBtn") return "Воспит. работы";
            if (btnName == "SettingsBtn") return "Настройки";
            return "";
        }

        private string GetButtonToolTip(string btnName)
        {
            if (btnName == "AnalyticsBtn") return "Аналитика";
            if (btnName == "ReportsBtn") return "Отчеты";
            if (btnName == "OlympiadsBtn") return "Олимпиады и конкурсы";
            if (btnName == "HonorBoardBtn") return "Доска почета";
            if (btnName == "EducationalEventsBtn") return "Воспитательные мероприятия";
            if (btnName == "SettingsBtn") return "Настройки";
            return "";
        }
    }
}