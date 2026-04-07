using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace GenioStudentsApp
{
    public partial class HonorBoardPage : Page
    {
        private bool filtersVisible = false;
        private List<int> selectedSpecialties = new List<int>();
        private List<int> selectedCourses = new List<int>();
        private int selectedYear = 0;
        private string currentSearchText = "";
        private Dictionary<CheckBox, int> specialtyCheckBoxes = new Dictionary<CheckBox, int>();
        private List<HonorDisplayItem> allHonorItems = new List<HonorDisplayItem>();
        private ICollectionView honorItemsView;
        private List<Specialization> allSpecializations = new List<Specialization>();
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();
        private Dictionary<int, string> studentSpecializationDict = new Dictionary<int, string>();
        private Dictionary<int, int> studentCourseDict = new Dictionary<int, int>();
        private Dictionary<int, DateTime> studentAdmissionDict = new Dictionary<int, DateTime>();
        private Dictionary<int, DateTime?> studentGraduationDict = new Dictionary<int, DateTime?>();

        public class HonorDisplayItem
        {
            public string FullName { get; set; }
            public string LastName { get; set; }
            public string FirstName { get; set; }
            public string MiddleName { get; set; }
            public int Course { get; set; }
            public string Group { get; set; }
            public string Specialization { get; set; }
            public DateTime AdmissionDate { get; set; }
            public DateTime GraduationDate { get; set; }
            public DateTime PlacementDate { get; set; }
            public int StudentId { get; set; }
            public int HonorId { get; set; }
        }

        public HonorBoardPage()
        {
            InitializeComponent();
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                if (HonorBoardGrid != null)
                {
                    var itemsSource = HonorBoardGrid.ItemsSource;
                    HonorBoardGrid.ItemsSource = null;
                    HonorBoardGrid.ItemsSource = itemsSource;
                }
            });
        }

        private void Page_Loaded(object sender, RoutedEventArgs e)
        {
            LoadGroupsDictionary();
            LoadAllStudentsData();
            LoadYearComboBox();
            LoadSpecialtiesFromDatabase();
            LoadDefaultFilters();
            LoadHonorBoardData();
        }

        // Загрузка словаря групп через хранимую процедуру usp_Groups_GetAll
        private void LoadGroupsDictionary()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Groups_GetAll();
                    groupsDict = result.ToDictionary(g => g.group_id, g => g.group_name);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Загрузка всех данных о студентах через хранимую процедуру usp_Students_GetAllWithDetails
        private void LoadAllStudentsData()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Students_GetAllWithDetails();

                    studentSpecializationDict.Clear();
                    studentCourseDict.Clear();
                    studentAdmissionDict.Clear();
                    studentGraduationDict.Clear();

                    foreach (var student in result)
                    {
                        // Сохраняем специальность студента
                        string specName = GetSpecializationNameById(student.specialization_id ?? 0);
                        studentSpecializationDict[student.student_id] = specName;

                        // Сохраняем курс студента
                        studentCourseDict[student.student_id] = student.course_number;

                        // Сохраняем дату поступления
                        studentAdmissionDict[student.student_id] = student.admission_date;

                        // Сохраняем дату окончания (если есть)
                        studentGraduationDict[student.student_id] = student.graduation_date;
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных студентов: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Загрузка списка годов из записей доски почета через хранимую процедуру usp_HonorBoard_GetAll
        private void LoadYearComboBox()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    YearComboBox.Items.Clear();
                    YearComboBox.Items.Add(new ComboBoxItem { Content = "За всё время", Tag = 0 });

                    var honorRecords = context.usp_HonorBoard_GetAll();
                    var years = honorRecords
                        .Select(h => h.placement_date.Year)
                        .Distinct()
                        .OrderByDescending(y => y)
                        .ToList();

                    foreach (var year in years)
                    {
                        YearComboBox.Items.Add(new ComboBoxItem { Content = year.ToString(), Tag = year });
                    }
                    YearComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки списка годов: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Загрузка специальностей через хранимую процедуру usp_Specializations_GetAll
        private void LoadSpecialtiesFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Specializations_GetAll();
                    allSpecializations = result.Select(r => new Specialization
                    {
                        specialization_id = r.specialization_id,
                        spec_name = r.spec_name
                    }).ToList();

                    SpecialtiesFilterPanel.Children.Clear();
                    specialtyCheckBoxes.Clear();

                    foreach (var specialty in allSpecializations)
                    {
                        var checkBox = new CheckBox
                        {
                            Content = specialty.spec_name,
                            Margin = new Thickness(0, 0, 0, 6),
                            Style = (Style)FindResource("ReportCheckBoxStyle"),
                            FontSize = 12,
                            Tag = specialty.specialization_id
                        };
                        checkBox.Checked += SpecialtyFilter_Changed;
                        checkBox.Unchecked += SpecialtyFilter_Changed;
                        specialtyCheckBoxes.Add(checkBox, specialty.specialization_id);
                        SpecialtiesFilterPanel.Children.Add(checkBox);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Получение названия специальности по ID
        private string GetSpecializationNameById(int specializationId)
        {
            var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == specializationId);
            return spec?.spec_name ?? "Не указана";
        }

        // Установка фильтров по умолчанию (все выбраны)
        private void LoadDefaultFilters()
        {
            foreach (var checkBox in specialtyCheckBoxes.Keys)
                checkBox.IsChecked = true;
            FilterCourse1.IsChecked = true;
            FilterCourse2.IsChecked = true;
            FilterCourse3.IsChecked = true;
            FilterCourse4.IsChecked = true;
            UpdateSelectedSpecialties();
            UpdateSelectedCourses();
        }

        // Загрузка данных доски почета с фильтрацией
        private void LoadHonorBoardData()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var honorRecords = context.usp_HonorBoard_GetAll();
                    var filteredRecords = honorRecords.AsEnumerable();

                    // Фильтр по году
                    if (selectedYear > 0)
                    {
                        filteredRecords = filteredRecords.Where(h => h.placement_date.Year == selectedYear);
                    }

                    // Фильтр по курсам
                    if (selectedCourses.Any())
                    {
                        filteredRecords = filteredRecords.Where(h =>
                        {
                            if (studentCourseDict.TryGetValue(h.student_id, out int course))
                                return selectedCourses.Contains(course);
                            return false;
                        });
                    }

                    // Фильтр по специальностям (через группу студента)
                    if (selectedSpecialties.Any())
                    {
                        filteredRecords = filteredRecords.Where(h =>
                        {
                            // Получаем ID специальности студента через его группу
                            using (var innerContext = new GenioStudentsEntities())
                            {
                                var student = innerContext.usp_Students_GetByIdWithDetails(h.student_id).FirstOrDefault();
                                if (student != null && student.specialization_id.HasValue)
                                    return selectedSpecialties.Contains(student.specialization_id.Value);
                            }
                            return false;
                        });
                    }

                    var sortedRecords = filteredRecords
                        .OrderByDescending(h => h.placement_date)
                        .ThenBy(h => h.last_name)
                        .ThenBy(h => h.first_name)
                        .ThenBy(h => h.middle_name)
                        .ToList();

                    allHonorItems = new List<HonorDisplayItem>();

                    foreach (var record in sortedRecords)
                    {
                        string groupName = "Не указана";
                        int studentGroupId = 0;
                        int studentCourse = 1;
                        DateTime studentAdmission = DateTime.Now;
                        DateTime studentGraduation = DateTime.Now.AddYears(4);
                        string specName = "Не указана";

                        // Получаем данные студента
                        using (var innerContext = new GenioStudentsEntities())
                        {
                            var student = innerContext.usp_Students_GetByIdWithDetails(record.student_id).FirstOrDefault();
                            if (student != null)
                            {
                                studentGroupId = student.group_id;
                                studentCourse = student.course_number;
                                studentAdmission = student.admission_date;
                                studentGraduation = student.graduation_date ?? student.admission_date.AddYears(4);
                                specName = GetSpecializationNameById(student.specialization_id ?? 0);
                                groupName = groupsDict.ContainsKey(studentGroupId) ? groupsDict[studentGroupId] : "Не указана";
                            }
                        }

                        allHonorItems.Add(new HonorDisplayItem
                        {
                            FullName = record.last_name + " " + record.first_name + " " + record.middle_name,
                            LastName = record.last_name,
                            FirstName = record.first_name,
                            MiddleName = record.middle_name,
                            Course = studentCourse,
                            Group = groupName,
                            Specialization = specName,
                            AdmissionDate = studentAdmission,
                            GraduationDate = studentGraduation,
                            PlacementDate = record.placement_date,
                            StudentId = record.student_id,
                            HonorId = record.honor_id
                        });
                    }

                    honorItemsView = CollectionViewSource.GetDefaultView(allHonorItems);
                    honorItemsView.Filter = HonorItemFilter;
                    HonorBoardGrid.ItemsSource = null;
                    HonorBoardGrid.ItemsSource = honorItemsView;
                    ExportExcelBtn.IsEnabled = allHonorItems.Any();
                    UpdateEditButtonState();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных доски почета: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Обновление состояния кнопки редактирования
        private void UpdateEditButtonState()
        {
            EditButton.IsEnabled = selectedYear > 0;
        }

        // Фильтр для поиска по элементам таблицы
        private bool HonorItemFilter(object item)
        {
            if (string.IsNullOrWhiteSpace(currentSearchText) || currentSearchText == "Поиск...")
                return true;
            var honorItem = item as HonorDisplayItem;
            if (honorItem == null) return false;
            string searchLower = currentSearchText.ToLower().Trim();
            var searchWords = searchLower.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var word in searchWords)
            {
                bool wordMatches =
                    honorItem.LastName.ToLower().Contains(word) ||
                    honorItem.FirstName.ToLower().Contains(word) ||
                    honorItem.MiddleName.ToLower().Contains(word) ||
                    honorItem.FullName.ToLower().Contains(word) ||
                    honorItem.Group.ToLower().Contains(word);
                if (!wordMatches) return false;
            }
            return true;
        }

        // Обновление выбранных специальностей
        private void UpdateSelectedSpecialties()
        {
            selectedSpecialties.Clear();
            foreach (var kvp in specialtyCheckBoxes)
            {
                if (kvp.Key.IsChecked == true)
                    selectedSpecialties.Add(kvp.Value);
            }
        }

        // Обновление выбранных курсов
        private void UpdateSelectedCourses()
        {
            selectedCourses.Clear();
            if (FilterCourse1.IsChecked == true) selectedCourses.Add(1);
            if (FilterCourse2.IsChecked == true) selectedCourses.Add(2);
            if (FilterCourse3.IsChecked == true) selectedCourses.Add(3);
            if (FilterCourse4.IsChecked == true) selectedCourses.Add(4);
        }

        // Обработчики поля поиска
        private void SearchTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (SearchTextBox.Text == "Поиск...")
            {
                SearchTextBox.Text = "";
                // Используем DynamicResource через FindResource
                SearchTextBox.Foreground = (SolidColorBrush)Application.Current.Resources["LightTextColor"];
            }
        }

        private void SearchTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(SearchTextBox.Text))
            {
                SearchTextBox.Text = "Поиск...";
                // Используем серый цвет для текста-подсказки
                SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 150, 150, 150));
            }
        }

        private void SearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            currentSearchText = SearchTextBox.Text;
            if (string.IsNullOrWhiteSpace(currentSearchText) || currentSearchText == "Поиск...")
                currentSearchText = "";
            ApplySearchFilter();
        }

        private void SearchTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                ApplySearchFilter();
                Keyboard.ClearFocus();
            }
        }

        private void ApplySearchFilter()
        {
            if (honorItemsView != null)
                honorItemsView.Refresh();
        }

        // Обработчик кнопки фильтров
        private void FiltersBtn_Click(object sender, RoutedEventArgs e)
        {
            filtersVisible = !filtersVisible;
            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Visible;
                FiltersPanel.Margin = new Thickness(20, 0, 20, 15);
                FiltersBtn.Style = (Style)FindResource("FiltersButtonActiveStyle");
            }
            else
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                FiltersPanel.Margin = new Thickness(20, 0, 20, 15);
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }
        }

        // Экспорт в CSV с базовым форматированием
        private void ExportExcelBtn_Click(object sender, RoutedEventArgs e)
        {
            var itemsToExport = honorItemsView?.Cast<HonorDisplayItem>().ToList() ?? allHonorItems;
            if (itemsToExport.Count == 0)
            {
                CustomMessageBox.Show("Нет данных для экспорта", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }
            try
            {
                SaveFileDialog saveDialog = new SaveFileDialog
                {
                    Filter = "CSV файлы (*.csv)|*.csv",
                    FileName = "Доска_почета_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".csv",
                    DefaultExt = ".csv"
                };
                if (saveDialog.ShowDialog() == true)
                {
                    using (var writer = new StreamWriter(saveDialog.FileName, false, System.Text.Encoding.UTF8))
                    {
                        // Шапка с разделителями
                        writer.WriteLine("ФИО;Курс;Группа;Специальность;Дата поступления;Дата окончания;Дата занесения на ДП");

                        // Данные
                        foreach (var item in itemsToExport)
                        {
                            writer.WriteLine(string.Format("\"{0}\";{1};\"{2}\";\"{3}\";{4};{5};{6}",
                                item.FullName,
                                item.Course,
                                item.Group,
                                item.Specialization,
                                item.AdmissionDate.ToString("dd.MM.yyyy"),
                                item.GraduationDate.ToString("dd.MM.yyyy"),
                                item.PlacementDate.ToString("dd.MM.yyyy")));
                        }
                    }
                    CustomMessageBox.Show("Данные успешно экспортированы!", "Успех",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка при экспорте: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Кнопка добавления новой записи на доску почета
        private void AddButton_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                var page = new AddHonorPage();
                mainWindow.MainFrame.Navigate(page);
            }
        }

        // Кнопка редактирования записей за выбранный год
        private void EditButton_Click(object sender, RoutedEventArgs e)
        {
            if (selectedYear > 0)
            {
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    var page = new AddHonorPage(selectedYear);
                    mainWindow.MainFrame.Navigate(page);
                }
            }
            else
            {
                CustomMessageBox.Show("Выберите конкретный год для редактирования", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
            }
        }

        // Сброс всех фильтров
        private void ClearFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            foreach (var checkBox in specialtyCheckBoxes.Keys)
                checkBox.IsChecked = true;
            FilterCourse1.IsChecked = true;
            FilterCourse2.IsChecked = true;
            FilterCourse3.IsChecked = true;
            FilterCourse4.IsChecked = true;
            YearComboBox.SelectedIndex = 0;
            SearchTextBox.Text = "Поиск...";
            SearchTextBox.Foreground = Brushes.Gray;
            currentSearchText = "";
            UpdateSelectedSpecialties();
            UpdateSelectedCourses();
            selectedYear = 0;
            LoadHonorBoardData();
        }

        // Обработчик изменения выбранного года
        private void YearComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (YearComboBox.SelectedItem is ComboBoxItem selectedItem)
            {
                selectedYear = selectedItem.Tag != null ? (int)selectedItem.Tag : 0;
                LoadHonorBoardData();
            }
        }

        // Обработчик изменения фильтра по специальностям
        private void SpecialtyFilter_Changed(object sender, RoutedEventArgs e)
        {
            UpdateSelectedSpecialties();
            LoadHonorBoardData();
        }

        // Обработчик изменения фильтра по курсам
        private void CourseFilter_Changed(object sender, RoutedEventArgs e)
        {
            UpdateSelectedCourses();
            LoadHonorBoardData();
        }

        // Обработчик клика по полю поиска
        private void SearchTextBox_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (SearchTextBox.Text == "Поиск...")
            {
                SearchTextBox.Text = "";
                SearchTextBox.Foreground = Brushes.White;
                SearchTextBox.Focus();
                e.Handled = true;
            }
        }

        // Двойной клик по строке таблицы - показ информации о студенте
        private void HonorBoardGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (HonorBoardGrid.SelectedItem is HonorDisplayItem selectedItem)
            {
                ShowStudentInfoModal(selectedItem.StudentId);
            }
        }

        // Отображение модального окна с информацией о студенте
        private void ShowStudentInfoModal(int studentId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();

                    if (result == null)
                    {
                        CustomMessageBox.Show("Студент не найден", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }

                    // Получаем цвета из текущей темы
                    var backgroundColor = (SolidColorBrush)Application.Current.Resources["ReportFrameColor"];
                    var textColor = (SolidColorBrush)Application.Current.Resources["LightTextColor"];
                    var secondaryTextColor = new SolidColorBrush(textColor.Color);
                    secondaryTextColor.Opacity = 0.8;

                    var infoWindow = new Window
                    {
                        Title = "Информация об учащемся: " + result.last_name + " " + result.first_name,
                        Width = 520,
                        Height = 450,
                        WindowStartupLocation = WindowStartupLocation.CenterOwner,
                        ResizeMode = ResizeMode.NoResize,
                        Background = backgroundColor,
                        WindowStyle = WindowStyle.SingleBorderWindow,
                        Owner = Application.Current.MainWindow,
                        ShowInTaskbar = false
                    };

                    var mainGrid = new Grid { Margin = new Thickness(25) };
                    mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                    mainGrid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
                    mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

                    var titleText = new TextBlock
                    {
                        Text = result.last_name + " " + result.first_name + " " + result.middle_name,
                        FontSize = 19,
                        FontWeight = FontWeights.SemiBold,
                        Foreground = textColor,
                        HorizontalAlignment = HorizontalAlignment.Center,
                        Margin = new Thickness(0, 0, 0, 20),
                        TextWrapping = TextWrapping.Wrap,
                        TextAlignment = TextAlignment.Center
                    };
                    Grid.SetRow(titleText, 0);
                    mainGrid.Children.Add(titleText);

                    var dataGrid = new Grid { Margin = new Thickness(5, 0, 5, 20) };
                    dataGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
                    dataGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

                    var labels = new[]
                    {
                "Дата рождения:", "Курс:", "Группа:", "Специальность:",
                "Дата поступления:", "Дата окончания:", "Телефон:", "Дом. телефон:"
            };

                    for (int i = 0; i < labels.Length; i++)
                    {
                        dataGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                    }

                    string groupName = groupsDict.ContainsKey(result.group_id) ? groupsDict[result.group_id] : "Не указана";
                    string specName = GetSpecializationNameById(result.specialization_id ?? 0);

                    var values = new[]
                    {
                result.birth_date.ToString("dd.MM.yyyy"),
                result.course_number.ToString(),
                groupName,
                specName,
                result.admission_date.ToString("dd.MM.yyyy"),
                result.graduation_date?.ToString("dd.MM.yyyy") ?? "Не указано",
                result.phone ?? "Не указано",
                result.home_phone ?? "Не указано"
            };

                    for (int i = 0; i < labels.Length; i++)
                    {
                        var label = new TextBlock
                        {
                            Text = labels[i],
                            FontSize = 13,
                            FontWeight = FontWeights.SemiBold,
                            Foreground = textColor,
                            VerticalAlignment = VerticalAlignment.Center,
                            Margin = new Thickness(0, 0, 20, 8)
                        };
                        Grid.SetRow(label, i);
                        Grid.SetColumn(label, 0);
                        dataGrid.Children.Add(label);

                        var value = new TextBlock
                        {
                            Text = values[i],
                            FontSize = 13,
                            Foreground = secondaryTextColor,
                            VerticalAlignment = VerticalAlignment.Center,
                            Margin = new Thickness(0, 0, 0, 8),
                            TextWrapping = TextWrapping.Wrap
                        };
                        Grid.SetRow(value, i);
                        Grid.SetColumn(value, 1);
                        dataGrid.Children.Add(value);
                    }
                    Grid.SetRow(dataGrid, 1);
                    mainGrid.Children.Add(dataGrid);

                    var closeButton = new Button
                    {
                        Content = "Закрыть",
                        Style = (Style)Application.Current.FindResource("AccentButtonStyle"),
                        Width = 130,
                        Height = 38,
                        HorizontalAlignment = HorizontalAlignment.Center,
                        Cursor = Cursors.Hand
                    };
                    closeButton.Click += (s, args) => infoWindow.Close();
                    Grid.SetRow(closeButton, 2);
                    mainGrid.Children.Add(closeButton);

                    infoWindow.Content = mainGrid;
                    infoWindow.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки информации о студенте: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
    }
}