using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace GenioStudentsApp
{
    public partial class StudentsPage : Page
    {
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
                // Регистрация горячих клавиш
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

                if (!string.IsNullOrWhiteSpace(currentSearchText) && currentSearchText != "Поиск...")
                {
                    string searchLower = currentSearchText.ToLower();
                    filteredStudents = filteredStudents
                        .Where(s => s.last_name.ToLower().Contains(searchLower) ||
                            s.first_name.ToLower().Contains(searchLower) ||
                            s.middle_name.ToLower().Contains(searchLower) ||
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
                    if (allStudents.Count > 0)
                    {
                        StudentsList.Children.Clear();
                        var messageText = new TextBlock
                        {
                            Text = "Нет учащихся, соответствующих выбранным фильтрам",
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
            if (student.student_id == selectedStudentId)
            {
                border.Style = (Style)FindResource("SelectedStudentItemStyle");
            }
            else
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }
            border.Tag = student.student_id;
            border.Cursor = Cursors.Hand;
            border.MouseLeftButtonDown += StudentItem_MouseLeftButtonDown;

            string groupName = student.Group?.group_name ?? "Не указана";

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var textBlock = new TextBlock
            {
                Text = student.last_name + " " + student.first_name + " " + student.middle_name + " • " + groupName,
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

        private void StudentInfoButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag != null)
            {
                int studentId = (int)button.Tag;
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
                        // Разделяем на Мероприятия (event_type_id != 6) и Воспитательные работы (event_type_id == 6)
                        var regularEvents = allStudentEvents.Where(e => e.event_type_id != 6).ToList();
                        var educationalEvents = allStudentEvents.Where(e => e.event_type_id == 6).ToList();

                        if (regularEvents.Any())
                        {
                            var regularHeader = new TextBlock
                            {
                                Text = "МЕРОПРИЯТИЯ",
                                Foreground = (SolidColorBrush)FindResource("AccentColor"),
                                FontSize = 14,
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
                                Text = "ВОСПИТАТЕЛЬНЫЕ РАБОТЫ",
                                Foreground = (SolidColorBrush)FindResource("AccentColor"),
                                FontSize = 14,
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

        private string GetStudentSpecializationName(int studentId)
        {
            if (studentSpecializationDict.TryGetValue(studentId, out string specName))
                return specName;
            return "Не указана";
        }

        /// <summary>
        /// Заполнение формы информацией об учащемся
        /// </summary>
        private void LoadStudentInfoToForm(Student student)
        {
            // Используем динамические ресурсы для цветов
            var textColor = (SolidColorBrush)FindResource("LightTextColor");
            var labelColor = (SolidColorBrush)FindResource("IconGrayColor");

            StudentNameValue.Text = student.last_name + " " + student.first_name + " " + student.middle_name;
            StudentNameValue.Foreground = textColor;

            StudentBirthDateValue.Text = student.birth_date.ToString("dd.MM.yyyy");
            StudentBirthDateValue.Foreground = textColor;

            StudentCourseValue.Text = student.course_number.ToString();
            StudentCourseValue.Foreground = textColor;

            StudentGroupValue.Text = student.Group?.group_name ?? "Не указана";
            StudentGroupValue.Foreground = textColor;

            StudentSpecializationValue.Text = GetStudentSpecializationName(student.student_id);
            StudentSpecializationValue.Foreground = textColor;

            StudentAdmissionDateValue.Text = student.admission_date.ToString("dd.MM.yyyy");
            StudentAdmissionDateValue.Foreground = textColor;

            StudentGraduationDateValue.Text = student.graduation_date?.ToString("dd.MM.yyyy") ?? "Не указано";
            StudentGraduationDateValue.Foreground = textColor;

            StudentPhoneValue.Text = student.phone ?? "Не указано";
            StudentPhoneValue.Foreground = textColor;

            StudentHomePhoneValue.Text = student.home_phone ?? "Не указано";
            StudentHomePhoneValue.Foreground = textColor;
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
    }
}