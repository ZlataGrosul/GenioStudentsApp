using System;
using System.Collections.Generic;
using System.Data.Entity.Core.Objects;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace GenioStudentsApp
{
    public partial class AddEditStudPage : Page
    {
        private bool isEditMode = false;
        private int studentId = 0;
        private TextBox currentDateTextBox = null;
        private List<Student> allStudents = new List<Student>();
        private List<Student> filteredStudents = new List<Student>();
        private Student selectedStudent = null;
        private bool isPhoneTextChanging = false;
        private bool isHomePhoneTextChanging = false;
        private List<GroupInfo> allGroups = new List<GroupInfo>();

        // Флаги для отслеживания источника перехода
        private string returnPage = "Students"; // По умолчанию возвращаемся на StudentsPage
        private int? returnEventId = null; // ID мероприятия при возврате на страницу редактирования

        // Класс для хранения информации о группе
        private class GroupInfo
        {
            public int GroupId { get; set; }
            public string GroupName { get; set; }
            public int SpecializationId { get; set; }
            public string SpecializationName { get; set; }
        }

        public AddEditStudPage()
        {
            InitializeComponent();
            Loaded += AddEditStudPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;

            this.Loaded += (s, e) =>
            {
                // Ctrl+S - Сохранить
                var saveBinding = new KeyBinding(ApplicationCommands.Save, Key.S, ModifierKeys.Control);
                var deleteBinding = new KeyBinding(ApplicationCommands.Delete, Key.Delete, ModifierKeys.None);

                this.InputBindings.Add(saveBinding);
                this.InputBindings.Add(deleteBinding);

                this.CommandBindings.Add(new CommandBinding(ApplicationCommands.Save, (s2, e2) =>
                {
                    if (Keyboard.FocusedElement is TextBox && ((TextBox)Keyboard.FocusedElement).AcceptsReturn)
                        return;
                    SaveButton_Click(null, null);
                }));

                this.CommandBindings.Add(new CommandBinding(ApplicationCommands.Delete, (s2, e2) =>
                {
                    if (Keyboard.FocusedElement is TextBox && ((TextBox)Keyboard.FocusedElement).IsFocused)
                        return;
                    if (ClearDeleteButton.IsEnabled)
                        ClearDeleteButton_Click(null, null);
                }));
            };
        }

        public AddEditStudPage(bool editMode) : this()
        {
            this.isEditMode = editMode;
        }

       
        public AddEditStudPage(bool editMode, string cameFromPage) : this()
        {
            this.isEditMode = editMode;
            SetReturnPage(cameFromPage);
        }

      
        public AddEditStudPage(bool editMode, string cameFromPage, int studentId) : this()
        {
            this.isEditMode = editMode;
            this.studentId = studentId;
            SetReturnPage(cameFromPage);
        }

        /// <summary>
        /// Устанавливает страницу для возврата
        /// </summary>
        private void SetReturnPage(string cameFromPage)
        {
            if (cameFromPage == "AddEditOlimp")
                returnPage = "AddEditOlimp";
            else if (cameFromPage == "AddEditEducationalEvent")
                returnPage = "AddEditEducationalEvent";
            else if (cameFromPage == "StudentsPage")
                returnPage = "Students";
            else
                returnPage = "Students";
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                RefreshStudentsList();
            });
        }

        private void AddEditStudPage_Loaded(object sender, RoutedEventArgs e)
        {
            LoadGroupsFromDatabase();
            LoadStudentsFromDatabase();

            if (isEditMode)
                SetupEditMode();
            else
                SetupAddMode();
            SetDefaultDates();
        }

        private void LoadGroupsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // ИСПРАВЛЕНО: true = только активные группы для выбора студента
                    var groupsResult = context.usp_Groups_GetAll(true).ToList();
                    allGroups = groupsResult.Select(g => new GroupInfo
                    {
                        GroupId = g.group_id,
                        GroupName = g.group_name,
                        SpecializationId = g.specialization_id,
                        SpecializationName = g.spec_name ?? "Не указана"
                    }).ToList();

                    GroupComboBox.Items.Clear();
                    foreach (var group in allGroups.OrderBy(g => g.GroupName))
                    {
                        GroupComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = group.GroupName,
                            Tag = group
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Загрузка студентов через хранимую процедуру usp_Students_GetAll
        private void LoadStudentsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var studentsResult = context.usp_Students_GetAll().ToList();
                    allStudents = studentsResult.Select(s => new Student
                    {
                        student_id = s.student_id,
                        last_name = s.last_name,
                        first_name = s.first_name,
                        middle_name = s.middle_name,
                        birth_date = s.birth_date,
                        phone = s.phone,
                        home_phone = s.home_phone,
                        admission_date = s.admission_date,
                        graduation_date = s.graduation_date,
                        course_number = s.course_number,
                        group_id = s.group_id
                    }).ToList();

                    filteredStudents = new List<Student>(allStudents);
                    RefreshStudentsList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки студентов: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void SetupEditMode()
        {
            EditModeHeader.Visibility = Visibility.Visible;
            EditModeSpacer.Visibility = Visibility.Visible;
            LeftHeaderText.Text = "Учащиеся";
            RightHeaderText.Text = "Редактирование учащегося";
            ClearDeleteButton.ToolTip = "Удалить учащегося";
            ClearDeleteImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
            SearchTextBox.GotFocus += SearchTextBox_GotFocus;
            SearchTextBox.LostFocus += SearchTextBox_LostFocus;
            SearchTextBox.TextChanged += SearchTextBox_TextChanged;
            if (studentId > 0)
                LoadStudentById(studentId);
        }

        private void SetupAddMode()
        {
            EditModeHeader.Visibility = Visibility.Collapsed;
            EditModeSpacer.Visibility = Visibility.Collapsed;
            LeftHeaderText.Text = "Учащиеся";
            RightHeaderText.Text = "Новый учащийся";
            ClearDeleteButton.ToolTip = "Очистить форму";
            ClearDeleteImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/cleanIcon.png"));
        }

        // Загрузка студента по ID через хранимую процедуру usp_Students_GetById
        private void LoadStudentById(int id)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var studentResult = context.usp_Students_GetById(id).FirstOrDefault();
                    if (studentResult != null)
                    {
                        selectedStudent = new Student
                        {
                            student_id = studentResult.student_id,
                            last_name = studentResult.last_name,
                            first_name = studentResult.first_name,
                            middle_name = studentResult.middle_name,
                            birth_date = studentResult.birth_date,
                            phone = studentResult.phone,
                            home_phone = studentResult.home_phone,
                            admission_date = studentResult.admission_date,
                            graduation_date = studentResult.graduation_date,
                            course_number = studentResult.course_number,
                            group_id = studentResult.group_id
                        };
                        LoadStudentData(selectedStudent);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки студента: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void RefreshStudentsList()
        {
            StudentsList.Children.Clear();
            foreach (var student in filteredStudents)
                CreateStudentItem(student);
        }

        private void CreateStudentItem(Student student)
        {
            var border = new Border
            {
                Background = (selectedStudent != null && student.student_id == selectedStudent.student_id) ? (SolidColorBrush)FindResource("AccentColor") : (SolidColorBrush)FindResource("CalendarDayHover"),
                CornerRadius = new CornerRadius(4),
                Height = 27,
                Margin = new Thickness(0, 0, 0, 5),
                Tag = student.student_id,
                Cursor = Cursors.Arrow
            };

            string groupName = GetGroupNameById(student.group_id);

            var textBlock = new TextBlock
            {
                Text = student.last_name + " " + student.first_name + " " + student.middle_name + " • " + groupName,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 0, 0)
            };

            border.Child = textBlock;
            StudentsList.Children.Add(border);
        }

        // Получение названия группы по ID
        private string GetGroupNameById(int groupId)
        {
            var group = allGroups.FirstOrDefault(g => g.GroupId == groupId);
            return group?.GroupName ?? "Не указана";
        }

        // Получение названия специальности по ID группы
        private string GetSpecializationNameByGroupId(int groupId)
        {
            var group = allGroups.FirstOrDefault(g => g.GroupId == groupId);
            return group?.SpecializationName ?? "Не указана";
        }

        // Получение ID группы по названию
        private int GetGroupIdByName(string groupName)
        {
            var group = allGroups.FirstOrDefault(g => g.GroupName == groupName);
            return group?.GroupId ?? 0;
        }

        private void LoadStudentData(Student student)
        {
            FullNameTextBox.Text = student.last_name + " " + student.first_name + " " + student.middle_name;

            switch (student.course_number)
            {
                case 1: Course1Radio.IsChecked = true; break;
                case 2: Course2Radio.IsChecked = true; break;
                case 3: Course3Radio.IsChecked = true; break;
                case 4: Course4Radio.IsChecked = true; break;
            }

            string groupName = GetGroupNameById(student.group_id);
            GroupComboBox.Text = groupName;
            SpecialtyTextBox.Text = GetSpecializationNameByGroupId(student.group_id);

            AdmissionDateTextBox.Text = student.admission_date.ToString("dd.MM.yyyy");
            if (student.graduation_date.HasValue)
                GraduationDateTextBox.Text = student.graduation_date.Value.ToString("dd.MM.yyyy");
            BirthDateTextBox.Text = student.birth_date.ToString("dd.MM.yyyy");
            PhoneTextBox.Text = student.phone;
            HomePhoneTextBox.Text = student.home_phone;
        }

        // Обработчик изменения выбранной группы
        private void GroupComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (GroupComboBox.SelectedItem is ComboBoxItem selectedItem && selectedItem.Tag is GroupInfo groupInfo)
            {
                SpecialtyTextBox.Text = groupInfo.SpecializationName;
            }
            else if (!string.IsNullOrWhiteSpace(GroupComboBox.Text))
            {
                var foundGroup = allGroups.FirstOrDefault(g => g.GroupName == GroupComboBox.Text);
                if (foundGroup != null)
                {
                    SpecialtyTextBox.Text = foundGroup.SpecializationName;
                }
                else
                {
                    SpecialtyTextBox.Text = "Группа не найдена";
                }
            }
            else
            {
                SpecialtyTextBox.Text = "";
            }
        }

        // Обработчик нажатия клавиш в комбобоксе группы
        private void GroupComboBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                var foundGroup = allGroups.FirstOrDefault(g => g.GroupName == GroupComboBox.Text);
                if (foundGroup != null)
                {
                    SpecialtyTextBox.Text = foundGroup.SpecializationName;
                }
                else if (!string.IsNullOrWhiteSpace(GroupComboBox.Text))
                {
                    SpecialtyTextBox.Text = "Группа не найдена";
                }
            }
        }

        private void SetDefaultDates()
        {
            if (!isEditMode || selectedStudent == null)
            {
                var today = DateTime.Now;
                AdmissionDateTextBox.Text = new DateTime(today.Year, 9, 1).ToString("dd.MM.yyyy");
                GraduationDateTextBox.Text = new DateTime(today.Year + 4, 6, 30).ToString("dd.MM.yyyy");
                BirthDateTextBox.Text = new DateTime(today.Year - 18, 1, 1).ToString("dd.MM.yyyy");
            }
        }

        private void AdmissionDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = AdmissionDateTextBox;
            ShowDatePicker(DateTime.TryParse(AdmissionDateTextBox.Text, out var d) ? d : DateTime.Now);
        }

        private void GraduationDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = GraduationDateTextBox;
            ShowDatePicker(DateTime.TryParse(GraduationDateTextBox.Text, out var d) ? d : DateTime.Now.AddYears(4));
        }

        private void BirthDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = BirthDateTextBox;
            ShowDatePicker(DateTime.TryParse(BirthDateTextBox.Text, out var d) ? d : DateTime.Now.AddYears(-18));
        }

        private void ShowDatePicker(DateTime initialDate)
        {
            DatePickerCalendar.SelectedDate = initialDate;
            DatePickerCalendar.DisplayDate = initialDate;
            if (currentDateTextBox == AdmissionDateTextBox)
                DatePickerPopup.PlacementTarget = AdmissionDateButton;
            else if (currentDateTextBox == GraduationDateTextBox)
                DatePickerPopup.PlacementTarget = GraduationDateButton;
            else
                DatePickerPopup.PlacementTarget = BirthDateButton;
            DatePickerPopup.IsOpen = true;
        }

        private void DatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DatePickerCalendar.SelectedDate.HasValue && currentDateTextBox != null)
            {
                currentDateTextBox.Text = DatePickerCalendar.SelectedDate.Value.ToString("dd.MM.yyyy");
                DatePickerPopup.IsOpen = false;
            }
        }

        private void SearchTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (SearchTextBox.Text == "Поиск...")
            {
                SearchTextBox.Text = "";
            }
        }

        private void SearchTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(SearchTextBox.Text))
            {
                SearchTextBox.Text = "Поиск...";
                SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
            }
        }

        private void SearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (isEditMode)
            {
                if (!string.IsNullOrWhiteSpace(SearchTextBox.Text) && SearchTextBox.Text != "Поиск...")
                    FilterStudents(SearchTextBox.Text);
                else if (string.IsNullOrWhiteSpace(SearchTextBox.Text))
                {
                    filteredStudents = new List<Student>(allStudents);
                    RefreshStudentsList();
                }
            }
        }

        private void FilterStudents(string searchText)
        {
            filteredStudents = allStudents.FindAll(s =>
                s.last_name.ToLower().Contains(searchText.ToLower()) ||
                s.first_name.ToLower().Contains(searchText.ToLower()) ||
                s.middle_name.ToLower().Contains(searchText.ToLower()) ||
                GetGroupNameById(s.group_id).ToLower().Contains(searchText.ToLower()));
            RefreshStudentsList();
        }

        private void PhoneTextBox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            foreach (char c in e.Text)
                if (!char.IsDigit(c) && c != '+' && c != '-' && c != '(' && c != ')' && c != ' ')
                {
                    e.Handled = true;
                    return;
                }
        }

        private void HomePhoneTextBox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            foreach (char c in e.Text)
                if (!char.IsDigit(c) && c != '+' && c != '-' && c != '(' && c != ')' && c != ' ')
                {
                    e.Handled = true;
                    return;
                }
        }

        private void PhoneTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!isPhoneTextChanging)
            {
                isPhoneTextChanging = true;
                FormatPhoneNumber(PhoneTextBox);
                isPhoneTextChanging = false;
            }
        }

        private void HomePhoneTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!isHomePhoneTextChanging)
            {
                isHomePhoneTextChanging = true;
                FormatPhoneNumber(HomePhoneTextBox);
                isHomePhoneTextChanging = false;
            }
        }

        private void FormatPhoneNumber(TextBox textBox)
        {
            string originalText = textBox.Text;
            int cursorPosition = textBox.SelectionStart;
            string digitsOnly = Regex.Replace(originalText, @"[^\d+]", "");
            bool hasPlus = digitsOnly.StartsWith("+");
            if (hasPlus) digitsOnly = digitsOnly.Substring(1);
            if (digitsOnly.Length > 12) digitsOnly = digitsOnly.Substring(0, 12);
            string formatted = hasPlus ? "+" : "";
            if (digitsOnly.Length >= 3)
            {
                formatted += digitsOnly.Substring(0, 3);
                if (digitsOnly.Length > 3) formatted += " (" + digitsOnly.Substring(3, Math.Min(2, digitsOnly.Length - 3));
                if (digitsOnly.Length > 5) formatted += ") " + digitsOnly.Substring(5, Math.Min(3, digitsOnly.Length - 5));
                if (digitsOnly.Length > 8) formatted += "-" + digitsOnly.Substring(8, Math.Min(2, digitsOnly.Length - 8));
                if (digitsOnly.Length > 10) formatted += "-" + digitsOnly.Substring(10, Math.Min(2, digitsOnly.Length - 10));
            }
            else formatted += digitsOnly;
            textBox.Text = formatted;
            if (cursorPosition <= originalText.Length)
            {
                int formattingDifference = formatted.Length - originalText.Length;
                int newPosition = cursorPosition + formattingDifference;
                newPosition = Math.Max(0, Math.Min(formatted.Length, newPosition));
                textBox.SelectionStart = newPosition;
            }
        }

        private int GetSelectedCourse()
        {
            if (Course1Radio.IsChecked == true) return 1;
            if (Course2Radio.IsChecked == true) return 2;
            if (Course3Radio.IsChecked == true) return 3;
            if (Course4Radio.IsChecked == true) return 4;
            return 1;
        }

        private bool SplitFullName(string fullName, out string lastName, out string firstName, out string middleName)
        {
            var parts = fullName.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            lastName = parts.Length > 0 ? parts[0] : "";
            firstName = parts.Length > 1 ? parts[1] : "";
            middleName = parts.Length > 2 ? parts[2] : "";
            return parts.Length >= 1;
        }

        /// <summary>
        /// Возврат на предыдущую страницу
        /// </summary>
        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            NavigateBack();
        }

        /// <summary>
        /// Навигация назад на страницу, с которой пришли
        /// </summary>
        private void NavigateBack()
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                mainWindow.LoadPage(returnPage);
            }
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            // Валидация полей
            if (string.IsNullOrWhiteSpace(FullNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите ФИО учащегося", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                FullNameTextBox.Focus();
                return;
            }
            if (string.IsNullOrWhiteSpace(GroupComboBox.Text))
            {
                CustomMessageBox.Show("Введите или выберите группу учащегося", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                GroupComboBox.Focus();
                return;
            }

            // Проверяем, существует ли выбранная группа
            int groupId = GetGroupIdByName(GroupComboBox.Text);
            if (groupId == 0)
            {
                CustomMessageBox.Show($"Группа '{GroupComboBox.Text}' не найдена. Пожалуйста, выберите группу из списка.",
                    "Ошибка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                GroupComboBox.Focus();
                return;
            }

            if (!DateTime.TryParse(BirthDateTextBox.Text, out DateTime birthDate))
            {
                CustomMessageBox.Show("Некорректный формат даты рождения", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                BirthDateTextBox.Focus();
                return;
            }

            if (birthDate > DateTime.Today)
            {
                CustomMessageBox.Show("Дата рождения не может быть позже сегодняшнего дня", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                BirthDateTextBox.Focus();
                return;
            }

            if (!DateTime.TryParse(AdmissionDateTextBox.Text, out DateTime admissionDate))
            {
                CustomMessageBox.Show("Некорректный формат даты поступления", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                AdmissionDateTextBox.Focus();
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    SplitFullName(FullNameTextBox.Text, out string lastName, out string firstName, out string middleName);
                    DateTime? graduationDate = DateTime.TryParse(GraduationDateTextBox.Text, out DateTime gd) ? gd : (DateTime?)null;
                    int courseNumber = GetSelectedCourse();

                    if (isEditMode && selectedStudent != null)
                    {
                        // Обновляем студента через хранимую процедуру usp_Students_Update
                        context.usp_Students_Update(
                            selectedStudent.student_id,
                            lastName,
                            firstName,
                            middleName,
                            birthDate,
                            PhoneTextBox.Text,
                            HomePhoneTextBox.Text,
                            admissionDate,
                            graduationDate,
                            courseNumber,
                            groupId
                        );
                        CustomMessageBox.Show("Изменения сохранены", "Сохранение",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                    }
                    else
                    {
                        // Создаем нового студента через хранимую процедуру usp_Students_Insert
                        ObjectParameter studentIdParam = new ObjectParameter("student_id", typeof(int));
                        context.usp_Students_Insert(
                            lastName,
                            firstName,
                            middleName,
                            birthDate,
                            PhoneTextBox.Text,
                            HomePhoneTextBox.Text,
                            admissionDate,
                            graduationDate,
                            courseNumber,
                            groupId,
                            studentIdParam
                        );
                        CustomMessageBox.Show("Новый учащийся добавлен", "Добавление",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                    }
                }

                // Возвращаемся на страницу, с которой пришли
                NavigateBack();
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ClearDeleteButton_Click(object sender, RoutedEventArgs e)
        {
            if (isEditMode && selectedStudent != null)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить этого учащегося?",
                    "Подтверждение удаления", CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);
                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            // Удаляем студента через хранимую процедуру usp_Students_Delete
                            context.usp_Students_Delete(selectedStudent.student_id);
                            context.SaveChanges();
                        }
                        selectedStudent = null;
                        LoadStudentsFromDatabase();
                        ClearForm();
                        CustomMessageBox.Show("Учащийся удален", "Удаление",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        CustomMessageBox.Show("Ошибка удаления: " + ex.Message, "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    }
                }
            }
            else
                ClearForm();
        }

        private void ClearForm()
        {
            FullNameTextBox.Text = "";
            Course1Radio.IsChecked = true;
            GroupComboBox.Text = "";
            GroupComboBox.SelectedItem = null;
            SpecialtyTextBox.Text = "";
            SetDefaultDates();
            PhoneTextBox.Text = "";
            HomePhoneTextBox.Text = "";
        }

        private void FullNameTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
                GroupComboBox.Focus();
        }
    }
}