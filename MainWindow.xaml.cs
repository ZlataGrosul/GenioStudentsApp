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
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            UpdateThemeIcon(isDarkTheme);
            UpdateLogo();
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

        private void UpdateLogo()
        {
            Dispatcher.Invoke(() =>
            {
                if (LogoImage == null) return;
                if (isMenuCollapsed)
                {
                    LogoImage.Source = new BitmapImage(new Uri("/Images/logoGenioShort.png", UriKind.Relative));
                }
                else
                {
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
            UpdateLogo();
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

            if (button.Name == "AnalyticsBtn") NavigateToPage("Analytics");
            else if (button.Name == "ReportsBtn") NavigateToPage("Reports");
            else if (button.Name == "OlympiadsBtn") NavigateToPage("Olympiads");
            else if (button.Name == "HonorBoardBtn") NavigateToPage("HonorBoard");
            else if (button.Name == "EducationalEventsBtn") NavigateToPage("EducationalEvents");
            else if (button.Name == "SettingsBtn") NavigateToPage("Settings");
        }

        private void NavigateToPage(string pageName)
        {
            UnsubscribeMenuEvents();
            try
            {
                if (pageName == "AddEditOlimp" || pageName == "AddEditStud" || pageName == "AddEditStudEdit" ||
                    pageName == "AddEditEvent" || pageName == "AddEditEducationalEvent" || pageName == "AddEditGroup" ||
                    pageName == "AddEditGroupEvent")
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
                EducationalEventsBtn.IsChecked = (pageName == "EducationalEvents" || pageName == "GroupEvents");
                SettingsBtn.IsChecked = (pageName == "Settings");
            }
            finally
            {
                SubscribeMenuEvents();
            }

            if (pageName == "Analytics") MainFrame.Navigate(new AnalyticsPage());
            else if (pageName == "Reports") MainFrame.Navigate(new ReportsPage("Olympiad"));
            else if (pageName == "Olympiads") MainFrame.Navigate(new OlimpPage());
            else if (pageName == "Students") MainFrame.Navigate(new StudentsPage());
            else if (pageName == "HonorBoard") MainFrame.Navigate(new HonorBoardPage());
            else if (pageName == "EducationalEvents") MainFrame.Navigate(new EducationalEventsPage());
            else if (pageName == "GroupEvents") MainFrame.Navigate(new GroupEventsPage());
            else if (pageName == "Settings") MainFrame.Navigate(new SettingsPage());
            else if (pageName == "AddEditOlimp" || pageName == "AddEditEvent") MainFrame.Navigate(new AddEditOlimpPage());
            else if (pageName == "AddEditEducationalEvent") MainFrame.Navigate(new AddEditEducationalEventPage());
            else if (pageName == "AddEditGroupEvent")
            {
                if (App.Current.Properties.Contains("CurrentEventId") && (int)App.Current.Properties["CurrentEventId"] > 0)
                {
                    MainFrame.Navigate(new AddEditGroupEventPage((int)App.Current.Properties["CurrentEventId"]));
                }
                else
                {
                    MainFrame.Navigate(new AddEditGroupEventPage());
                }
            }
        }

        public void LoadPage(string pageName) => NavigateToPage(pageName);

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
                    Process.Start(new ProcessStartInfo { FileName = helpPath, UseShellExecute = true });
                }
                else
                {
                    CustomMessageBox.Show("Файл справки не найден.", "Справка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка открытия справки: " + ex.Message, "Ошибка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ThemeToggleBtn_Click(object sender, RoutedEventArgs e) => ThemeManager.Instance.IsDarkTheme = !ThemeManager.Instance.IsDarkTheme;

        private void CollapseBtn_Click(object sender, RoutedEventArgs e) => ToggleMenuCollapse();

        private void UpdateButtonsLayout()
        {
            if (ButtonsContainer == null) return;

            if (isMenuCollapsed)
            {
                ButtonsContainer.Orientation = Orientation.Vertical;
                ButtonsContainer.HorizontalAlignment = HorizontalAlignment.Center;

                // Для вертикального расположения - отступы снизу
                ThemeToggleBtn.Margin = new Thickness(0, 0, 0, 15);
                HelpBtn.Margin = new Thickness(0, 0, 0, 15);
                CollapseBtn.Margin = new Thickness(0, 0, 0, 0);

                // Фиксируем размеры кнопок, чтобы иконки не "прыгали"
                ThemeToggleBtn.Width = 40;
                ThemeToggleBtn.Height = 40;
                HelpBtn.Width = 40;
                HelpBtn.Height = 40;
                CollapseBtn.Width = 40;
                CollapseBtn.Height = 40;

                // Выравниваем содержимое кнопок по центру
                ThemeToggleBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                ThemeToggleBtn.VerticalContentAlignment = VerticalAlignment.Center;
                HelpBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                HelpBtn.VerticalContentAlignment = VerticalAlignment.Center;
                CollapseBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                CollapseBtn.VerticalContentAlignment = VerticalAlignment.Center;

                // Фиксируем размеры иконок
                if (ThemeIcon != null)
                {
                    ThemeIcon.Width = 24;
                    ThemeIcon.Height = 24;
                    ThemeIcon.Margin = new Thickness(0);
                    ThemeIcon.VerticalAlignment = VerticalAlignment.Center;
                }
            }
            else
            {
                ButtonsContainer.Orientation = Orientation.Horizontal;
                ButtonsContainer.HorizontalAlignment = HorizontalAlignment.Center;

                // Для горизонтального расположения - отступы справа
                ThemeToggleBtn.Margin = new Thickness(0, 0, 15, 0);
                HelpBtn.Margin = new Thickness(0, 0, 15, 0);
                CollapseBtn.Margin = new Thickness(0, 0, 0, 0);

                // Фиксируем размеры кнопок
                ThemeToggleBtn.Width = 40;
                ThemeToggleBtn.Height = 40;
                HelpBtn.Width = 40;
                HelpBtn.Height = 40;
                CollapseBtn.Width = 40;
                CollapseBtn.Height = 40;

                // Выравниваем содержимое кнопок по центру
                ThemeToggleBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                ThemeToggleBtn.VerticalContentAlignment = VerticalAlignment.Center;
                HelpBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                HelpBtn.VerticalContentAlignment = VerticalAlignment.Center;
                CollapseBtn.HorizontalContentAlignment = HorizontalAlignment.Center;
                CollapseBtn.VerticalContentAlignment = VerticalAlignment.Center;

                // Фиксируем размеры иконок
                if (ThemeIcon != null)
                {
                    ThemeIcon.Width = 24;
                    ThemeIcon.Height = 24;
                    ThemeIcon.Margin = new Thickness(0);
                    ThemeIcon.VerticalAlignment = VerticalAlignment.Center;
                }
            }
        }

        private void CenterLogo()
        {
            if (LogoBorder == null) return;
            LogoBorder.SizeChanged -= LogoBorder_SizeChanged;
            LogoBorder.SizeChanged += LogoBorder_SizeChanged;
            UpdateLogoPosition();
        }

        private void LogoBorder_SizeChanged(object sender, SizeChangedEventArgs e) => UpdateLogoPosition();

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
                LogoInnerBorder.Width = double.NaN;
                LogoInnerBorder.Height = double.NaN;
                LogoInnerBorder.HorizontalAlignment = HorizontalAlignment.Stretch;
                LogoInnerBorder.VerticalAlignment = VerticalAlignment.Stretch;
                LogoImage.HorizontalAlignment = HorizontalAlignment.Center;
                LogoImage.VerticalAlignment = VerticalAlignment.Center;
                LogoImage.Width = double.NaN;
                LogoImage.Height = 50;
                LogoImage.Margin = new Thickness(0);
            }
        }

        public void NavigateToSettingsWithReturn(string returnPage, int eventId = 0, int participationId = 0, bool fullEditMode = false)
        {
            App.Current.Properties["ReturnToPage"] = returnPage;
            if (eventId > 0) App.Current.Properties["ReturnEventId"] = eventId;
            if (participationId > 0) App.Current.Properties["ReturnParticipationId"] = participationId;
            if (fullEditMode) App.Current.Properties["ReturnFullEditMode"] = fullEditMode;
            MainFrame.Navigate(new SettingsPage());
            UpdateActiveMenuButton("Settings");
            LockMenu(true);
        }

        public void ReturnToPreviousPage()
        {
            if (App.Current.Properties.Contains("ReturnToPage"))
            {
                string returnPage = App.Current.Properties["ReturnToPage"].ToString();
                if (returnPage == "AddEditGroupEventPage")
                {
                    int eventId = 0;
                    if (App.Current.Properties.Contains("ReturnEventId"))
                    {
                        eventId = (int)App.Current.Properties["ReturnEventId"];
                        App.Current.Properties.Remove("ReturnEventId");
                    }
                    int participationId = 0;
                    if (App.Current.Properties.Contains("ReturnParticipationId"))
                    {
                        participationId = (int)App.Current.Properties["ReturnParticipationId"];
                        App.Current.Properties.Remove("ReturnParticipationId");
                    }
                    bool fullEditMode = false;
                    if (App.Current.Properties.Contains("ReturnFullEditMode"))
                    {
                        fullEditMode = (bool)App.Current.Properties["ReturnFullEditMode"];
                        App.Current.Properties.Remove("ReturnFullEditMode");
                    }
                    App.Current.Properties.Remove("ReturnToPage");

                    AddEditGroupEventPage targetPage = eventId > 0 ? new AddEditGroupEventPage(eventId) : new AddEditGroupEventPage();
                    targetPage.SetIsLoadingFromSettings(true);
                    MainFrame.Navigate(targetPage);
                    UpdateActiveMenuButton("EducationalEvents");
                    LockMenu(true);
                }
            }
        }

        private void ToggleMenuCollapse()
        {
            isMenuCollapsed = !isMenuCollapsed;
            MenuColumn.Width = new GridLength(isMenuCollapsed ? collapsedWidth : expandedWidth);
            UpdateLogo();
            UpdateLogoPosition();

            foreach (object child in MenuStackPanel.Children)
            {
                if (child is RadioButton rb)
                {
                    if (isMenuCollapsed)
                    {
                        rb.Content = "";
                        rb.ToolTip = GetButtonToolTip(rb.Name);
                        rb.Padding = new Thickness(0);
                        rb.Margin = new Thickness(0, 0, 0, 5);
                    }
                    else
                    {
                        rb.Content = GetButtonContent(rb.Name);
                        rb.ToolTip = null;
                        rb.Padding = new Thickness(12, 8, 12, 8);
                        rb.Margin = new Thickness(0, 0, 0, 5);
                    }

                    rb.HorizontalContentAlignment = HorizontalAlignment.Center;
                }
            }

            UpdateButtonsLayout();

            if (CollapseIcon != null)
            {
                CollapseIcon.RenderTransformOrigin = new Point(0.5, 0.5);
                CollapseIcon.RenderTransform = new ScaleTransform { ScaleX = isMenuCollapsed ? -1 : 1 };
                CollapseBtn.ToolTip = isMenuCollapsed ? "Развернуть меню" : "Свернуть меню";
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