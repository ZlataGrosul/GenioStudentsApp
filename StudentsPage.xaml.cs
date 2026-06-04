using Microsoft.Win32;
using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Data.Entity.Core.Objects;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Data.OleDb;
using System.Data;

namespace GenioStudentsApp
{
    public partial class StudentsPage : Page
    {
        private bool isStudentsSortedAscending = true;
        private bool showArchivedStudents = false;
        private bool filtersVisible = false;
        private bool studentInfoVisible = false;
        private int selectedStudentId = 0;
        private Student selectedStudent = null;
        private List<Student> allStudents = new List<Student>();
        private List<Student> filteredStudents = new List<Student>();
        private List<StudentEvent> studentEvents = new List<StudentEvent>();
        private List<Specialization> allSpecializations = new List<Specialization>();
        private string currentSearchText = "";
        private List<int> selectedSpecializationIds = new List<int>();
        private List<int> selectedCourses = new List<int>() { 1, 2, 3, 4 };
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();
        private Dictionary<int, string> studentSpecializationDict = new Dictionary<int, string>();

        public StudentsPage()
        {
            InitializeComponent();
            Loaded += StudentsPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
            this.Loaded += (s, e) =>
            {
                CommandBinding addBindingCmd = new CommandBinding(ApplicationCommands.New, (s2, e2) => AddButton_Click(null, null));
                CommandBinding editBindingCmd = new CommandBinding(ApplicationCommands.Open, (s2, e2) => EditButton_Click(null, null));

                this.CommandBindings.Add(addBindingCmd);
                this.CommandBindings.Add(editBindingCmd);

                KeyBinding addKeyBinding = new KeyBinding(ApplicationCommands.New, Key.N, ModifierKeys.Control);
                KeyBinding editKeyBinding = new KeyBinding(ApplicationCommands.Open, Key.E, ModifierKeys.Control);

                this.InputBindings.Add(addKeyBinding);
                this.InputBindings.Add(editKeyBinding);
            };
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                if (filteredStudents.Any())
                {
                    UpdateStudentsList();
                }
                if (selectedStudent != null && studentEvents.Any())
                {
                    LoadEventsForStudent(selectedStudentId);
                }
                if (selectedStudent != null && studentInfoVisible)
                {
                    LoadStudentInfoToForm(selectedStudent);
                }
            });
        }

        private void StudentsPage_Loaded(object sender, RoutedEventArgs e)
        {
            StudentsModeBtn.IsChecked = true;
            ModeSelector.Margin = new Thickness(2, 0, 0, 0);

            LoadSpecializationsFromDatabase();
            LoadAllStudentsFromDatabase();
            CreateSpecializationCheckBoxes();
            selectedCourses = new List<int> { 1, 2, 3, 4 };
            Course1.IsChecked = true;
            Course2.IsChecked = true;
            Course3.IsChecked = true;
            Course4.IsChecked = true;
            SearchTextBox.TextChanged += SearchTextBox_TextChanged;
            ApplyAllFilters();
        }

        private void LoadSpecializationsFromDatabase()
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
                    }).OrderBy(s => s.spec_name).ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadAllStudentsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Students_GetAllWithDetails();
                    allStudents = new List<Student>();
                    studentSpecializationDict.Clear();

                    foreach (var r in result)
                    {
                        var student = new Student
                        {
                            student_id = r.student_id,
                            last_name = r.last_name,
                            first_name = r.first_name,
                            middle_name = r.middle_name,
                            birth_date = r.birth_date,
                            phone = r.phone,
                            home_phone = r.home_phone,
                            admission_date = r.admission_date,
                            graduation_date = r.graduation_date,
                            course_number = r.course_number,
                            group_id = r.group_id,
                            Group = new Group
                            {
                                group_name = r.group_name ?? "Не указана",
                                specialization_id = r.specialization_id ?? 0
                            }
                        };
                        allStudents.Add(student);

                        if (r.specialization_id.HasValue && !string.IsNullOrEmpty(r.spec_name))
                        {
                            studentSpecializationDict[student.student_id] = r.spec_name;
                        }
                        else
                        {
                            studentSpecializationDict[student.student_id] = "Не указана";
                        }
                    }

                    allStudents = allStudents.OrderBy(s => s.last_name).ThenBy(s => s.first_name).ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки учащихся: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ResetFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            currentSearchText = "";
            SearchTextBox.Text = "Поиск...";
            SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));

            foreach (var child in SpecializationFilters.Children)
            {
                if (child is CheckBox cb)
                {
                    cb.IsChecked = true;
                    if (cb.Tag is int specId && !selectedSpecializationIds.Contains(specId))
                        selectedSpecializationIds.Add(specId);
                }
            }

            Course1.IsChecked = true;
            Course2.IsChecked = true;
            Course3.IsChecked = true;
            Course4.IsChecked = true;

            selectedCourses.Clear();
            selectedCourses.AddRange(new[] { 1, 2, 3, 4 });

            ApplyAllFilters();
        }

        // Сортировка студентов по алфавиту
        private void SortStudentsButton_Click(object sender, RoutedEventArgs e)
        {
            isStudentsSortedAscending = !isStudentsSortedAscending;

            if (isStudentsSortedAscending)
            {
                SortStudentsImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/sortUpIcon.png"));
                filteredStudents = filteredStudents.OrderBy(s => s.last_name).ThenBy(s => s.first_name).ToList();
            }
            else
            {
                SortStudentsImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/sortDownIcon.png"));
                filteredStudents = filteredStudents.OrderByDescending(s => s.last_name).ThenByDescending(s => s.first_name).ToList();
            }

            UpdateStudentsList();

            if (filteredStudents.Count > 0)
            {
                SelectStudent(filteredStudents[0].student_id);
            }
        }

        private void CreateSpecializationCheckBoxes()
        {
            SpecializationFilters.Children.Clear();
            selectedSpecializationIds.Clear();

            foreach (var spec in allSpecializations)
            {
                var checkBox = new CheckBox
                {
                    Content = spec.spec_name,
                    Tag = spec.specialization_id,
                    Margin = new Thickness(0, 0, 0, 8),
                    Style = (Style)FindResource("ReportCheckBoxStyle"),
                    FontSize = 12,
                    IsChecked = true
                };

                checkBox.Checked += SpecializationCheckBox_Changed;
                checkBox.Unchecked += SpecializationCheckBox_Changed;

                selectedSpecializationIds.Add(spec.specialization_id);
                SpecializationFilters.Children.Add(checkBox);
            }
        }

        private void ApplyAllFilters()
        {
            try
            {
                filteredStudents = new List<Student>(allStudents);

                // Фильтр по активности студентов (если чекбокс "Показать архивных" не выбран)
                if (!showArchivedStudents)
                {
                    filteredStudents = filteredStudents.Where(s => IsStudentActive(s)).ToList();
                }

                if (!string.IsNullOrWhiteSpace(currentSearchText) && currentSearchText != "Поиск...")
                {
                    string searchLower = currentSearchText.ToLower();
                    filteredStudents = filteredStudents
                        .Where(s => s.last_name.ToLower().Contains(searchLower) ||
                            s.first_name.ToLower().Contains(searchLower) ||
                            (s.middle_name?.ToLower() ?? "").Contains(searchLower) ||
                            (s.Group?.group_name ?? "").ToLower().Contains(searchLower))
                        .ToList();
                }

                if (selectedSpecializationIds.Count > 0 && selectedSpecializationIds.Count < allSpecializations.Count)
                {
                    filteredStudents = filteredStudents
                        .Where(s => s.Group != null && selectedSpecializationIds.Contains(s.Group.specialization_id))
                        .ToList();
                }

                if (selectedCourses.Count > 0 && selectedCourses.Count < 4)
                {
                    filteredStudents = filteredStudents
                        .Where(s => selectedCourses.Contains(s.course_number))
                        .ToList();
                }

                UpdateStudentsList();

                if (filteredStudents.Count > 0)
                {
                    if (selectedStudentId > 0 && filteredStudents.Any(s => s.student_id == selectedStudentId))
                    {
                        SelectStudent(selectedStudentId);
                    }
                    else
                    {
                        SelectStudent(filteredStudents[0].student_id);
                    }
                }
                else
                {
                    EventsList.Children.Clear();
                    selectedStudent = null;
                    selectedStudentId = 0;

                    StudentsList.Children.Clear();
                    string message = showArchivedStudents
                        ? "Нет учащихся, соответствующих выбранным фильтрам"
                        : "Нет активных учащихся\nВключите 'Показать архивных' для отображения всех записей";

                    var messageText = new TextBlock
                    {
                        Text = message,
                        Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                        FontSize = 14,
                        HorizontalAlignment = HorizontalAlignment.Center,
                        VerticalAlignment = VerticalAlignment.Center,
                        TextAlignment = TextAlignment.Center,
                        Margin = new Thickness(0, 20, 0, 0)
                    };
                    StudentsList.Children.Add(messageText);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка применения фильтров: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void UpdateStudentsList()
        {
            StudentsList.Children.Clear();
            foreach (var student in filteredStudents)
            {
                CreateStudentItem(student);
            }
        }

        private void CreateStudentItem(Student student)
        {
            var border = new Border();

            // Проверяем, является ли студент архивным
            bool isArchived = !IsStudentActive(student);

            if (student.student_id == selectedStudentId)
            {
                border.Style = (Style)FindResource("SelectedStudentItemStyle");
            }
            else if (isArchived)
            {
                border.Style = (Style)FindResource("ArchivedUnselectedStudentItemStyle");
            }
            else
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }

            border.Tag = student.student_id;
            border.Cursor = Cursors.Hand;
            border.MouseLeftButtonDown += StudentItem_MouseLeftButtonDown;

            string groupName = student.Group?.group_name ?? "Не указана";

            // Добавляем пометку "(архив)" для архивных студентов
            string studentDisplayName = student.last_name + " " + student.first_name + " " + student.middle_name;
            if (isArchived)
            {
                studentDisplayName = studentDisplayName + " (архив)";
            }

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var textBlock = new TextBlock
            {
                Text = studentDisplayName + " • " + groupName,
                Style = (Style)FindResource("StudentListItemTextStyle"),
                TextTrimming = TextTrimming.CharacterEllipsis
            };

            var infoButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 25,
                Height = 25,
                Tag = student.student_id,
                ToolTip = "Подробная информация",
                Margin = new Thickness(0, 0, 5, 0)
            };

            var infoImage = new Image
            {
                Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/infoIcon.png")),
                Width = 13,
                Height = 13,
                Stretch = Stretch.Uniform
            };

            infoButton.Content = infoImage;
            infoButton.Click += StudentInfoButton_Click;

            Grid.SetColumn(textBlock, 0);
            Grid.SetColumn(infoButton, 1);
            grid.Children.Add(textBlock);
            grid.Children.Add(infoButton);
            border.Child = grid;
            StudentsList.Children.Add(border);
        }

        // Выделение элемента при нажатии на кнопку информации
        private void StudentInfoButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag != null)
            {
                int studentId = (int)button.Tag;

                // Снимаем выделение со всех элементов
                foreach (Border border in StudentsList.Children)
                {
                    border.Style = (Style)FindResource("UnselectedStudentItemStyle");
                }

                // Находим и выделяем выбранный элемент
                foreach (Border border in StudentsList.Children)
                {
                    if (border.Tag != null && border.Tag.ToString() == studentId.ToString())
                    {
                        border.Style = (Style)FindResource("SelectedStudentItemStyle");
                        break;
                    }
                }

                selectedStudentId = studentId;
                LoadSelectedStudentInfo(studentId);
                if (selectedStudent != null)
                {
                    ShowStudentInfo();
                }
            }
        }

        private void LoadEventsForStudent(int studentId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_StudentEvents_GetByStudentWithEvents(studentId);

                    var allStudentEvents = result.Select(r => new
                    {
                        r.participation_id,
                        r.student_id,
                        r.event_id,
                        r.result,
                        r.event_name,
                        r.event_date,
                        r.event_type_id,
                        r.event_level,
                        r.event_location
                    }).OrderByDescending(e => e.event_date).ToList();

                    EventsList.Children.Clear();

                    if (allStudentEvents.Any())
                    {
                        var regularEvents = allStudentEvents.Where(e => e.event_type_id != 6).ToList();
                        var educationalEvents = allStudentEvents.Where(e => e.event_type_id == 6).ToList();

                        if (regularEvents.Any())
                        {
                            var regularHeader = new TextBlock
                            {
                                Text = "Мероприятия",
                                Foreground = (SolidColorBrush)FindResource("EventDateTextColor"),
                                FontSize = 12,
                                FontWeight = FontWeights.Bold,
                                Margin = new Thickness(0, 0, 0, 10)
                            };
                            EventsList.Children.Add(regularHeader);

                            foreach (var resultItem in regularEvents)
                            {
                                CreateEventCardFromData(resultItem);
                            }
                        }

                        if (regularEvents.Any() && educationalEvents.Any())
                        {
                            var separator = new Border
                            {
                                Height = 2,
                                Background = (SolidColorBrush)FindResource("AccentColor"),
                                Margin = new Thickness(0, 15, 0, 15),
                                Opacity = 0.5
                            };
                            EventsList.Children.Add(separator);
                        }

                        if (educationalEvents.Any())
                        {
                            var educationalHeader = new TextBlock
                            {
                                Text = "Воспитательные работы",
                                Foreground = (SolidColorBrush)FindResource("EventDateTextColor"),
                                FontSize = 12,
                                FontWeight = FontWeights.Bold,
                                Margin = new Thickness(0, 0, 0, 10)
                            };
                            EventsList.Children.Add(educationalHeader);

                            foreach (var resultItem in educationalEvents)
                            {
                                CreateEventCardFromData(resultItem);
                            }
                        }
                    }
                    else
                    {
                        var messageText = new TextBlock
                        {
                            Text = "Учащийся не участвовал в мероприятиях",
                            Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                            FontSize = 14,
                            HorizontalAlignment = HorizontalAlignment.Center,
                            VerticalAlignment = VerticalAlignment.Center,
                            TextAlignment = TextAlignment.Center,
                            Margin = new Thickness(0, 20, 0, 0)
                        };
                        EventsList.Children.Add(messageText);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки мероприятий: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void CreateEventCardFromData(dynamic result)
        {
            var border = new Border();
            border.Style = (Style)FindResource("EventCardStyle");
            border.Margin = new Thickness(0, 0, 0, 7);

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var nameTextBlock = new TextBlock
            {
                Text = result.event_name,
                Style = (Style)FindResource("CardTextStyle"),
                TextTrimming = TextTrimming.CharacterEllipsis
            };

            string resultText = !string.IsNullOrEmpty(result.result) ? " - " + result.result : "";
            var dateTextBlock = new TextBlock
            {
                Text = ((DateTime)result.event_date).ToString("dd.MM.yyyy") + resultText,
                Foreground = (SolidColorBrush)FindResource("WindowBackground"),
                FontSize = 11,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 0, 10, 0)
            };

            Grid.SetColumn(nameTextBlock, 0);
            Grid.SetColumn(dateTextBlock, 1);
            grid.Children.Add(nameTextBlock);
            grid.Children.Add(dateTextBlock);
            border.Child = grid;
            EventsList.Children.Add(border);
        }

        private void SelectStudent(int studentId)
        {
            ResetStudentSelection();
            foreach (Border border in StudentsList.Children)
            {
                if (border.Tag != null && border.Tag.ToString() == studentId.ToString())
                {
                    border.Style = (Style)FindResource("SelectedStudentItemStyle");
                    LoadSelectedStudentInfo(studentId);
                    LoadEventsForStudent(studentId);
                    break;
                }
            }
            selectedStudentId = studentId;
        }

        private void ResetStudentSelection()
        {
            foreach (Border border in StudentsList.Children)
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }
        }

        private void LoadSelectedStudentInfo(int studentId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();
                    if (result != null)
                    {
                        selectedStudent = new Student
                        {
                            student_id = result.student_id,
                            last_name = result.last_name,
                            first_name = result.first_name,
                            middle_name = result.middle_name,
                            birth_date = result.birth_date,
                            phone = result.phone,
                            home_phone = result.home_phone,
                            admission_date = result.admission_date,
                            graduation_date = result.graduation_date,
                            course_number = result.course_number,
                            group_id = result.group_id,
                            Group = new Group
                            {
                                group_name = result.group_name ?? "Не указана",
                                specialization_id = result.specialization_id ?? 0
                            }
                        };

                        if (result.specialization_id.HasValue && !string.IsNullOrEmpty(result.spec_name))
                        {
                            studentSpecializationDict[studentId] = result.spec_name;
                        }
                        else
                        {
                            studentSpecializationDict[studentId] = "Не указана";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки информации об учащемся: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Проверяет, является ли студент активным (не архивным)
        private bool IsStudentActive(Student student)
        {
            if (!student.graduation_date.HasValue)
                return true;

            int graduationYear = student.graduation_date.Value.Year;
            int currentYear = DateTime.Now.Year;

            // Если год окончания меньше текущего года - студент архивный
            // Если год окончания больше или равен текущему году - студент активный
            return graduationYear >= currentYear;
        }
        private string GetStudentSpecializationName(int studentId)
        {
            if (studentSpecializationDict.TryGetValue(studentId, out string specName))
                return specName;
            return "Не указана";
        }

        // Заполнение формы информацией об учащемся с правильным выравниванием
        private void LoadStudentInfoToForm(Student student)
        {
            var textColor = (SolidColorBrush)FindResource("LightTextColor");

            // ФИО
            StudentNameValue.Text = student.last_name + " " + student.first_name + " " + student.middle_name;
            StudentNameValue.Foreground = textColor;
            StudentNameValue.TextWrapping = TextWrapping.Wrap;
            StudentNameValue.VerticalAlignment = VerticalAlignment.Top;

            // Дата рождения
            StudentBirthDateValue.Text = student.birth_date.ToString("dd.MM.yyyy");
            StudentBirthDateValue.Foreground = textColor;
            StudentBirthDateValue.VerticalAlignment = VerticalAlignment.Top;

            // Курс
            StudentCourseValue.Text = student.course_number.ToString();
            StudentCourseValue.Foreground = textColor;
            StudentCourseValue.VerticalAlignment = VerticalAlignment.Top;

            // Группа
            StudentGroupValue.Text = student.Group?.group_name ?? "Не указана";
            StudentGroupValue.Foreground = textColor;
            StudentGroupValue.TextWrapping = TextWrapping.Wrap;
            StudentGroupValue.VerticalAlignment = VerticalAlignment.Top;

            // Специальность
            string specName = GetStudentSpecializationName(student.student_id);
            StudentSpecializationValue.Text = specName;
            StudentSpecializationValue.Foreground = textColor;
            StudentSpecializationValue.TextWrapping = TextWrapping.Wrap;
            StudentSpecializationValue.VerticalAlignment = VerticalAlignment.Top;

            // Дата поступления
            StudentAdmissionDateValue.Text = student.admission_date.ToString("dd.MM.yyyy");
            StudentAdmissionDateValue.Foreground = textColor;
            StudentAdmissionDateValue.VerticalAlignment = VerticalAlignment.Top;

            // Дата окончания
            StudentGraduationDateValue.Text = student.graduation_date?.ToString("dd.MM.yyyy") ?? "Не указано";
            StudentGraduationDateValue.Foreground = textColor;
            StudentGraduationDateValue.VerticalAlignment = VerticalAlignment.Top;

            // Телефон
            StudentPhoneValue.Text = student.phone ?? "Не указано";
            StudentPhoneValue.Foreground = textColor;
            StudentPhoneValue.TextWrapping = TextWrapping.Wrap;
            StudentPhoneValue.VerticalAlignment = VerticalAlignment.Top;

            // Домашний телефон
            StudentHomePhoneValue.Text = student.home_phone ?? "Не указано";
            StudentHomePhoneValue.Foreground = textColor;
            StudentHomePhoneValue.TextWrapping = TextWrapping.Wrap;
            StudentHomePhoneValue.VerticalAlignment = VerticalAlignment.Top;
        }
        private void StudentItem_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border != null && border.Tag != null)
            {
                int.TryParse(border.Tag.ToString(), out int studentId);
                if (e.ClickCount == 2)
                {
                    selectedStudentId = studentId;
                    LoadSelectedStudentInfo(studentId);
                    ShowStudentInfo();
                }
                else
                {
                    SelectStudent(studentId);
                }
            }
        }

        private void ShowStudentInfo()
        {
            if (selectedStudent == null)
            {
                CustomMessageBox.Show("Выберите учащегося", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                filtersVisible = false;
                EventsSection.Margin = new Thickness(10, 0, 20, 15);
                EventsSection.Height = Double.NaN;
                EventsSection.VerticalAlignment = VerticalAlignment.Stretch;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }

            RightSectionTitle.Text = "Об учащемся";
            EventsSection.Visibility = Visibility.Collapsed;
            StudentInfoSection.Visibility = Visibility.Visible;
            studentInfoVisible = true;
            LoadStudentInfoToForm(selectedStudent);
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            RightSectionTitle.Text = "Мероприятия учащегося";
            StudentInfoSection.Visibility = Visibility.Collapsed;
            EventsSection.Visibility = Visibility.Visible;
            studentInfoVisible = false;

            if (selectedStudentId > 0)
            {
                LoadEventsForStudent(selectedStudentId);
            }
        }

        private void AddButton_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                var page = new AddEditStudPage(false, "StudentsPage");
                mainWindow.MainFrame.Navigate(page);
                mainWindow.LockMenu(true);
            }
        }

        private void EditButton_Click(object sender, RoutedEventArgs e)
        {
            if (selectedStudentId > 0)
            {
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    var page = new AddEditStudPage(true, "StudentsPage", selectedStudentId);
                    mainWindow.MainFrame.Navigate(page);
                    mainWindow.LockMenu(true);
                }
            }
            else
            {
                CustomMessageBox.Show("Выберите учащегося для редактирования", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
            }
        }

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
            ApplyAllFilters();
        }

        private void SpecializationCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            var checkBox = sender as CheckBox;
            if (checkBox != null && checkBox.Tag is int specId)
            {
                if (checkBox.IsChecked == true)
                {
                    if (!selectedSpecializationIds.Contains(specId))
                        selectedSpecializationIds.Add(specId);
                }
                else
                {
                    selectedSpecializationIds.Remove(specId);
                }
                ApplyAllFilters();
            }
        }

        private void CourseCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            var checkBox = sender as CheckBox;
            if (checkBox != null)
            {
                int courseNumber = 0;
                if (checkBox.Name == "Course1") courseNumber = 1;
                else if (checkBox.Name == "Course2") courseNumber = 2;
                else if (checkBox.Name == "Course3") courseNumber = 3;
                else if (checkBox.Name == "Course4") courseNumber = 4;

                if (checkBox.IsChecked == true)
                {
                    if (!selectedCourses.Contains(courseNumber))
                        selectedCourses.Add(courseNumber);
                }
                else
                {
                    selectedCourses.Remove(courseNumber);
                }
                ApplyAllFilters();
            }
        }

        private void FiltersBtn_Click(object sender, RoutedEventArgs e)
        {
            filtersVisible = !filtersVisible;

            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Visible;
                EventsSection.Visibility = Visibility.Visible;
                StudentInfoSection.Visibility = Visibility.Collapsed;
                studentInfoVisible = false;
                EventsSection.Margin = new Thickness(10, 0, 20, 245);
                EventsSection.Height = 260;
                EventsSection.VerticalAlignment = VerticalAlignment.Top;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonActiveStyle");
                RightSectionTitle.Text = "Мероприятия учащегося";
            }
            else
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                EventsSection.Margin = new Thickness(10, 0, 20, 15);
                EventsSection.Height = Double.NaN;
                EventsSection.VerticalAlignment = VerticalAlignment.Stretch;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }
        }

        private void ViewMode_Checked(object sender, RoutedEventArgs e)
        {
            var button = sender as RadioButton;
            if (button != null)
            {
                if (button.Name == "StudentsModeBtn")
                {
                    ModeSelector.Margin = new Thickness(2, 0, 0, 0);
                }
                else if (button.Name == "EventsModeBtn")
                {
                    ModeSelector.Margin = new Thickness(121, 0, 0, 0);
                }

                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    if (button.Name == "StudentsModeBtn")
                    {
                        mainWindow.LoadPage("Students");
                    }
                    else if (button.Name == "EventsModeBtn")
                    {
                        mainWindow.LoadPage("Olympiads");
                    }
                }
            }
        }

        private void ReportBtn_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow?.MainFrame != null)
            {
                ReportsPage.SelectedStudentId = selectedStudentId;
                mainWindow.MainFrame.Navigate(new ReportsPage("Student"));
                mainWindow.UpdateActiveMenuButton("Reports");
            }
        }

        private async void ImportBtn_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog
            {
                Title = "Выберите файл Excel с данными студентов",
                Filter = "Excel файлы (*.xlsx;*.xls)|*.xlsx;*.xls|Все файлы (*.*)|*.*",
                DefaultExt = ".xlsx"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                try
                {
                    ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

                    var importedStudents = new List<ExcelStudentData>();
                    var missingGroups = new List<string>();
                    var missingSpecializations = new List<string>();
                    var invalidRows = new List<string>();
                    var studentsAdded = 0;

                    var existingGroups = new Dictionary<string, GroupInfo>();
                    var groupSpecializations = new Dictionary<int, string>();

                    using (var context = new GenioStudentsEntities())
                    {
                        var groups = context.usp_Groups_GetAll(null).ToList();
                        foreach (var g in groups)
                        {
                            existingGroups[g.group_name] = new GroupInfo
                            {
                                group_id = g.group_id,
                                specialization_id = g.specialization_id,
                                group_name = g.group_name
                            };

                            var spec = context.usp_Specializations_GetById(g.specialization_id).FirstOrDefault();
                            groupSpecializations[g.group_id] = spec?.spec_name ?? "";
                        }
                    }

                    List<dynamic> existingStudents = null;
                    using (var context = new GenioStudentsEntities())
                    {
                        existingStudents = context.usp_Students_GetAll().ToList<dynamic>();
                    }

                    using (var package = new ExcelPackage(new FileInfo(openFileDialog.FileName)))
                    {
                        var worksheet = package.Workbook.Worksheets[0];

                        if (worksheet == null)
                        {
                            CustomMessageBox.Show("Не найден лист в файле Excel", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                            return;
                        }

                        if (worksheet.Dimension == null)
                        {
                            CustomMessageBox.Show("Файл не содержит данных (пустой лист)", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                            return;
                        }

                        int rowCount = worksheet.Dimension.Rows;
                        int colCount = worksheet.Dimension.Columns;

                        string debugInfo = $"Найдено строк: {rowCount}, столбцов: {colCount}\n";

                        if (rowCount >= 1)
                        {
                            debugInfo += "\nЗаголовки:\n";
                            for (int c = 1; c <= Math.Min(colCount, 8); c++)
                            {
                                var header = worksheet.Cells[1, c].Value?.ToString() ?? "null";
                                debugInfo += $"Столбец {c}: {header}\n";
                            }
                        }

                        if (rowCount >= 2)
                        {
                            debugInfo += "\nПример данных из строки 2:\n";
                            for (int c = 1; c <= Math.Min(colCount, 8); c++)
                            {
                                var val = worksheet.Cells[2, c].Value?.ToString() ?? "null";
                                debugInfo += $"Столбец {c}: {val}\n";
                            }
                        }

                        CustomMessageBox.Show(debugInfo, "Информация о файле",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

                        if (colCount < 3)
                        {
                            CustomMessageBox.Show("Файл должен содержать минимум 3 столбца:\n1. ФИО\n2. Дата рождения\n3. Курс",
                                "Ошибка формата", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                            return;
                        }

                        for (int row = 2; row <= rowCount; row++)
                        {
                            try
                            {
                                var fio = worksheet.Cells[row, 1].Value?.ToString()?.Trim();

                                if (string.IsNullOrEmpty(fio))
                                    continue;

                                var birthDateObj = worksheet.Cells[row, 2].Value;
                                var courseObj = worksheet.Cells[row, 3].Value;

                                string groupName = null;
                                if (colCount >= 4)
                                    groupName = worksheet.Cells[row, 4].Value?.ToString()?.Trim();

                                string specializationName = null;
                                if (colCount >= 5)
                                    specializationName = worksheet.Cells[row, 5].Value?.ToString()?.Trim();

                                DateTime? admissionDateObj = null;
                                if (colCount >= 6)
                                    admissionDateObj = worksheet.Cells[row, 6].Value as DateTime?;

                                string phone = null;
                                if (colCount >= 7)
                                    phone = worksheet.Cells[row, 7].Value?.ToString()?.Trim();

                                string homePhone = null;
                                if (colCount >= 8)
                                    homePhone = worksheet.Cells[row, 8].Value?.ToString()?.Trim();

                                string[] fioParts = fio.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                                if (fioParts.Length < 2)
                                {
                                    invalidRows.Add($"Строка {row}: ФИО должно содержать минимум фамилию и имя. Получено: \"{fio}\"");
                                    continue;
                                }

                                string lastName = fioParts[0];
                                string firstName = fioParts[1];
                                string middleName = fioParts.Length > 2 ? fioParts[2] : null;

                                DateTime birthDate;
                                if (birthDateObj == null)
                                {
                                    invalidRows.Add($"Строка {row}: не указана дата рождения для {fio}");
                                    continue;
                                }

                                if (birthDateObj is DateTime dt)
                                {
                                    birthDate = dt;
                                }
                                else if (double.TryParse(birthDateObj.ToString(), out double excelDate))
                                {
                                    birthDate = DateTime.FromOADate(excelDate);
                                }
                                else if (!DateTime.TryParse(birthDateObj.ToString(), out birthDate))
                                {
                                    invalidRows.Add($"Строка {row}: некорректная дата рождения \"{birthDateObj}\" для {fio}");
                                    continue;
                                }

                                int courseNumber;
                                if (courseObj == null)
                                {
                                    invalidRows.Add($"Строка {row}: не указан курс для {fio}");
                                    continue;
                                }

                                string courseStr = courseObj.ToString();
                                if (!int.TryParse(courseStr, out courseNumber) || courseNumber < 1 || courseNumber > 4)
                                {
                                    string digitsOnly = new string(courseStr.Where(c => char.IsDigit(c)).ToArray());
                                    if (!string.IsNullOrEmpty(digitsOnly) && int.TryParse(digitsOnly, out courseNumber) && courseNumber >= 1 && courseNumber <= 4)
                                    {
                                    }
                                    else
                                    {
                                        invalidRows.Add($"Строка {row}: курс должен быть от 1 до 4, получено \"{courseStr}\" для {fio}");
                                        continue;
                                    }
                                }

                                if (string.IsNullOrEmpty(groupName))
                                {
                                    missingGroups.Add($"Строка {row}: название группы не указано для {fio}");
                                    continue;
                                }

                                if (!existingGroups.ContainsKey(groupName))
                                {
                                    missingGroups.Add($"Строка {row}: группа \"{groupName}\" не найдена в базе данных для {fio}");
                                    continue;
                                }

                                var group = existingGroups[groupName];

                                DateTime admissionDate;
                                if (admissionDateObj == null)
                                {
                                    admissionDate = new DateTime(DateTime.Now.Year, 9, 1);
                                }
                                else
                                {
                                    admissionDate = admissionDateObj.Value;
                                }

                                bool isDuplicate = false;
                                if (existingStudents != null)
                                {
                                    var existing = existingStudents.FirstOrDefault(s =>
                                    {
                                        try
                                        {
                                            string sMiddle = s.middle_name ?? "";
                                            string middle = middleName ?? "";
                                            return s.last_name == lastName &&
                                                   s.first_name == firstName &&
                                                   sMiddle == middle &&
                                                   s.birth_date == birthDate;
                                        }
                                        catch { return false; }
                                    });

                                    if (existing != null)
                                    {
                                        invalidRows.Add($"Строка {row}: студент {fio} ({birthDate:dd.MM.yyyy}) уже существует");
                                        isDuplicate = true;
                                    }
                                }

                                if (isDuplicate)
                                    continue;

                                importedStudents.Add(new ExcelStudentData
                                {
                                    LastName = lastName,
                                    FirstName = firstName,
                                    MiddleName = middleName,
                                    BirthDate = birthDate,
                                    CourseNumber = courseNumber,
                                    GroupId = group.group_id,
                                    AdmissionDate = admissionDate,
                                    Phone = phone,
                                    HomePhone = homePhone
                                });
                            }
                            catch (Exception ex)
                            {
                                invalidRows.Add($"Строка {row}: ошибка обработки - {ex.Message}");
                            }
                        }
                    }

                    if (importedStudents.Count > 0)
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            foreach (var student in importedStudents)
                            {
                                try
                                {
                                    var studentIdParam = new ObjectParameter("student_id", typeof(int));

                                    context.usp_Students_Insert(
                                        student.LastName,
                                        student.FirstName,
                                        string.IsNullOrEmpty(student.MiddleName) ? null : student.MiddleName,
                                        student.BirthDate,
                                        string.IsNullOrEmpty(student.Phone) ? null : student.Phone,
                                        string.IsNullOrEmpty(student.HomePhone) ? null : student.HomePhone,
                                        student.AdmissionDate,
                                        null,
                                        student.CourseNumber,
                                        student.GroupId,
                                        studentIdParam
                                    );

                                    studentsAdded++;
                                }
                                catch (Exception ex)
                                {
                                    invalidRows.Add($"{student.LastName} {student.FirstName}: ошибка БД - {ex.Message}");
                                }
                            }
                        }
                    }

                    string message = $"Импорт завершен!\n\nДобавлено студентов: {studentsAdded}\n" +
                                     $"Найдено для импорта: {importedStudents.Count}\n" +
                                     $"Всего обработано строк: {importedStudents.Count + invalidRows.Count + missingGroups.Count + missingSpecializations.Count + 2}\n";

                    if (missingGroups.Count > 0)
                    {
                        message += $"\nГруппа не найдена: {missingGroups.Count}\n";
                        foreach (var item in missingGroups.Take(5))
                            message += $"   • {item}\n";
                    }

                    if (missingSpecializations.Count > 0)
                    {
                        message += $"\nСпециальность не соответствует: {missingSpecializations.Count}\n";
                        foreach (var item in missingSpecializations.Take(5))
                            message += $"   • {item}\n";
                    }

                    if (invalidRows.Count > 0)
                    {
                        message += $"\nОшибки: {invalidRows.Count}\n";
                        foreach (var item in invalidRows.Take(5))
                            message += $"   • {item}\n";
                    }

                    CustomMessageBox.Show(message, "Результат импорта",
                        CustomMessageBoxButton.OK,
                        studentsAdded > 0 ? CustomMessageBoxIcon.Information : CustomMessageBoxIcon.Warning);

                    if (studentsAdded > 0)
                    {
                        LoadAllStudentsFromDatabase();
                        ApplyAllFilters();
                    }
                }
                catch (Exception ex)
                {
                    CustomMessageBox.Show($"Ошибка импорта: {ex.Message}\n\n{ex.StackTrace}", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ АРХИВНЫХ УЧАЩИХСЯ ====================

        private void ShowArchivedStudentsCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            showArchivedStudents = true;
            ApplyAllFilters();
        }

        private void ShowArchivedStudentsCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            showArchivedStudents = false;
            ApplyAllFilters();
        }
        private class ExcelStudentData
        {
            public string LastName { get; set; }
            public string FirstName { get; set; }
            public string MiddleName { get; set; }
            public DateTime BirthDate { get; set; }
            public int CourseNumber { get; set; }
            public int GroupId { get; set; }
            public DateTime AdmissionDate { get; set; }
            public string Phone { get; set; }
            public string HomePhone { get; set; }
        }

        private class GroupInfo
        {
            public int group_id { get; set; }
            public int specialization_id { get; set; }
            public string group_name { get; set; }
        }

    }
}