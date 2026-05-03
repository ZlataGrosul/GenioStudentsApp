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
using System.Windows.Media.Imaging;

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
        private Dictionary<int, string> studentPhotoPathDict = new Dictionary<int, string>();
        private Dictionary<int, int> studentGroupIdDict = new Dictionary<int, int>();

        // Путь к изображению-заглушке
        private string placeholderImagePath;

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
            public string PhotoPath { get; set; }
        }

        public HonorBoardPage()
        {
            InitializeComponent();
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;

            // Устанавливаем путь к изображению-заглушке
            placeholderImagePath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "placeholder.png");

            // Если файла нет, создаем его или используем другой путь
            if (!File.Exists(placeholderImagePath))
            {
                // Альтернативный путь - в папке Resources
                placeholderImagePath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "placeholder.png");
            }

            this.Loaded += (s, e) =>
            {
                // Регистрация горячих клавиш
                var addBinding = new KeyBinding(ApplicationCommands.New, Key.N, ModifierKeys.Control);
                var editBinding = new KeyBinding(ApplicationCommands.Open, Key.E, ModifierKeys.Control);

                this.InputBindings.Add(addBinding);
                this.InputBindings.Add(editBinding);

                var addCommand = new RoutedCommand("Add", typeof(HonorBoardPage));
                var editCommand = new RoutedCommand("Edit", typeof(HonorBoardPage));

                this.CommandBindings.Add(new CommandBinding(addCommand, (s2, e2) => AddButton_Click(null, null)));
                this.CommandBindings.Add(new CommandBinding(editCommand, (s2, e2) => EditButton_Click(null, null)));

                CommandBinding addBindingCmd = new CommandBinding(ApplicationCommands.New, (s2, e2) => AddButton_Click(null, null));
                CommandBinding editBindingCmd = new CommandBinding(ApplicationCommands.Open, (s2, e2) => EditButton_Click(null, null));

                this.CommandBindings.Add(addBindingCmd);
                this.CommandBindings.Add(editBindingCmd);
            };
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
        private void LoadGroupsDictionary()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Groups_GetAll(false);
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
                    studentPhotoPathDict.Clear();
                    studentGroupIdDict.Clear();

                    foreach (var student in result)
                    {
                        // Сохраняем специальность студента
                        string specName = GetSpecializationNameById(student.specialization_id ?? 0);
                        if (!studentSpecializationDict.ContainsKey(student.student_id))
                            studentSpecializationDict.Add(student.student_id, specName);

                        // Сохраняем курс студента
                        if (!studentCourseDict.ContainsKey(student.student_id))
                            studentCourseDict.Add(student.student_id, student.course_number);

                        // Сохраняем дату поступления
                        if (!studentAdmissionDict.ContainsKey(student.student_id))
                            studentAdmissionDict.Add(student.student_id, student.admission_date);

                        // Сохраняем дату окончания (если есть)
                        if (!studentGraduationDict.ContainsKey(student.student_id))
                            studentGraduationDict.Add(student.student_id, student.graduation_date);

                        // Сохраняем ID группы
                        if (!studentGroupIdDict.ContainsKey(student.student_id))
                            studentGroupIdDict.Add(student.student_id, student.group_id);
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
                    var years = new List<int>();
                    foreach (var record in honorRecords)
                    {
                        int year = GetPlacementDateFromRecord(record).Year;
                        if (!years.Contains(year))
                            years.Add(year);
                    }
                    years = years.OrderByDescending(y => y).ToList();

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

        // Вспомогательный метод для получения placement_date из динамического результата
        private DateTime GetPlacementDateFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("placement_date");
                if (property != null)
                    return (DateTime)property.GetValue(record);
            }
            catch { }
            return DateTime.MinValue;
        }

        // Вспомогательный метод для получения photo_path из динамического результата
        private string GetPhotoPathFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("photo_path");
                if (property != null)
                {
                    return property.GetValue(record) as string;
                }
            }
            catch { }
            return null;
        }

        // Вспомогательный метод для получения student_id из динамического результата
        private int GetStudentIdFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("student_id");
                if (property != null)
                    return (int)property.GetValue(record);
            }
            catch { }
            return 0;
        }

        // Вспомогательный метод для получения honor_id из динамического результата
        private int GetHonorIdFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("honor_id");
                if (property != null)
                    return (int)property.GetValue(record);
            }
            catch { }
            return 0;
        }

        // Загрузка специальностей через хранимую процедуру usp_Specializations_GetAll
        private void LoadSpecialtiesFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Specializations_GetAll();
                    allSpecializations = new List<Specialization>();
                    foreach (var r in result)
                    {
                        allSpecializations.Add(new Specialization
                        {
                            specialization_id = r.specialization_id,
                            spec_name = r.spec_name
                        });
                    }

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

        // Получение ID специальности студента по ID студента
        private int GetStudentSpecializationId(int studentId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var student = context.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();
                    if (student != null)
                    {
                        return student.specialization_id ?? 0;
                    }
                }
            }
            catch { }
            return 0;
        }

        // Вспомогательные методы для получения полей из динамических результатов
        private string GetLastNameFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("last_name");
                if (property != null)
                    return property.GetValue(record) as string ?? "";
            }
            catch { }
            return "";
        }

        private string GetFirstNameFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("first_name");
                if (property != null)
                    return property.GetValue(record) as string ?? "";
            }
            catch { }
            return "";
        }

        private string GetMiddleNameFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("middle_name");
                if (property != null)
                    return property.GetValue(record) as string ?? "";
            }
            catch { }
            return "";
        }

        // Загрузка данных доски почета с фильтрацией
        private void LoadHonorBoardData()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // Получаем все записи доски почета и сразу материализуем в список
                    var honorRecordsRaw = context.usp_HonorBoard_GetAll().ToList();

                    // Создаем список для хранения обработанных записей
                    var processedRecords = new List<dynamic>();

                    foreach (var record in honorRecordsRaw)
                    {
                        processedRecords.Add(record);
                    }

                    // Загружаем пути к фото (материализуем отдельно)
                    studentPhotoPathDict.Clear();
                    foreach (var record in honorRecordsRaw)
                    {
                        int studentId = GetStudentIdFromRecord(record);
                        string photoPath = GetPhotoPathFromRecord(record);
                        if (!string.IsNullOrEmpty(photoPath) && !studentPhotoPathDict.ContainsKey(studentId))
                        {
                            studentPhotoPathDict.Add(studentId, photoPath);
                        }
                    }

                    // Фильтр по году
                    var filteredRecords = honorRecordsRaw.AsEnumerable();
                    if (selectedYear > 0)
                    {
                        filteredRecords = filteredRecords.Where(h => GetPlacementDateFromRecord(h).Year == selectedYear);
                    }

                    // Фильтр по курсам
                    if (selectedCourses.Any())
                    {
                        filteredRecords = filteredRecords.Where(h =>
                        {
                            int studentId = GetStudentIdFromRecord(h);
                            if (studentCourseDict.ContainsKey(studentId))
                                return selectedCourses.Contains(studentCourseDict[studentId]);
                            return false;
                        });
                    }

                    // Фильтр по специальностям
                    if (selectedSpecialties.Any())
                    {
                        filteredRecords = filteredRecords.Where(h =>
                        {
                            int studentId = GetStudentIdFromRecord(h);
                            int specId = GetStudentSpecializationId(studentId);
                            return selectedSpecialties.Contains(specId);
                        });
                    }

                    var sortedRecords = filteredRecords
                        .OrderByDescending(h => GetPlacementDateFromRecord(h))
                        .ThenBy(h => GetLastNameFromRecord(h))
                        .ThenBy(h => GetFirstNameFromRecord(h))
                        .ThenBy(h => GetMiddleNameFromRecord(h))
                        .ToList();

                    allHonorItems = new List<HonorDisplayItem>();

                    foreach (var record in sortedRecords)
                    {
                        int studentId = GetStudentIdFromRecord(record);
                        int honorId = GetHonorIdFromRecord(record);
                        DateTime placementDate = GetPlacementDateFromRecord(record);
                        string lastName = GetLastNameFromRecord(record);
                        string firstName = GetFirstNameFromRecord(record);
                        string middleName = GetMiddleNameFromRecord(record);

                        string groupName = "Не указана";
                        if (studentGroupIdDict.ContainsKey(studentId) && groupsDict.ContainsKey(studentGroupIdDict[studentId]))
                        {
                            groupName = groupsDict[studentGroupIdDict[studentId]];
                        }

                        int studentCourse = studentCourseDict.ContainsKey(studentId) ? studentCourseDict[studentId] : 1;
                        DateTime studentAdmission = studentAdmissionDict.ContainsKey(studentId) ? studentAdmissionDict[studentId] : DateTime.Now;
                        DateTime studentGraduation = studentGraduationDict.ContainsKey(studentId) && studentGraduationDict[studentId].HasValue
                            ? studentGraduationDict[studentId].Value
                            : studentAdmission.AddYears(4);
                        string specName = studentSpecializationDict.ContainsKey(studentId) ? studentSpecializationDict[studentId] : "Не указана";
                        string photoPath = studentPhotoPathDict.ContainsKey(studentId) ? studentPhotoPathDict[studentId] : null;

                        allHonorItems.Add(new HonorDisplayItem
                        {
                            FullName = lastName + " " + firstName + " " + middleName,
                            LastName = lastName,
                            FirstName = firstName,
                            MiddleName = middleName,
                            Course = studentCourse,
                            Group = groupName,
                            Specialization = specName,
                            AdmissionDate = studentAdmission,
                            GraduationDate = studentGraduation,
                            PlacementDate = placementDate,
                            StudentId = studentId,
                            HonorId = honorId,
                            PhotoPath = photoPath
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
                SearchTextBox.Foreground = (SolidColorBrush)Application.Current.Resources["LightTextColor"];
            }
        }

        private void SearchTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(SearchTextBox.Text))
            {
                SearchTextBox.Text = "Поиск...";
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
                        writer.WriteLine("ФИО;Курс;Группа;Специальность;Дата поступления;Дата окончания;Дата занесения на ДП");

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
                var infoWindow = new StudentInfoWindow(selectedItem.StudentId);
                infoWindow.Owner = Application.Current.MainWindow;
                infoWindow.ShowDialog();
            }
        }

        
    }
}