using System;
using System.Collections.Generic;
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
        private List<Specialization> allSpecializations = new List<Specialization>();
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();
        private bool cameFromAddEditOlimp = false;
        private bool cameFromStudentsPage = false;

        public AddEditStudPage()
        {
            InitializeComponent();
            Loaded += AddEditStudPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        public AddEditStudPage(bool editMode) : this()
        {
            this.isEditMode = editMode;
        }

        public AddEditStudPage(bool editMode, string cameFromPage) : this()
        {
            this.isEditMode = editMode;
            if (cameFromPage == "AddEditOlimp")
                cameFromAddEditOlimp = true;
            else if (cameFromPage == "StudentsPage")
                cameFromStudentsPage = true;
        }

        public AddEditStudPage(bool editMode, string cameFromPage, int studentId) : this()
        {
            this.isEditMode = editMode;
            this.studentId = studentId;
            if (cameFromPage == "AddEditOlimp")
                cameFromAddEditOlimp = true;
            else if (cameFromPage == "StudentsPage")
                cameFromStudentsPage = true;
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
            // Временно отключаем загрузку данных из БД для тестирования
            // LoadSpecializationsFromDatabase();
            // LoadGroupsFromDatabase();
            // LoadStudentsFromDatabase();

            // Создаем пустые списки для тестирования
            allSpecializations = new List<Specialization>();
            groupsDict = new Dictionary<int, string>();
            allStudents = new List<Student>();
            filteredStudents = new List<Student>();

            if (isEditMode)
                SetupEditMode();
            else
                SetupAddMode();
            SetDefaultDates();
        }

        private void LoadSpecializationsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    allSpecializations = context.Specializations.ToList();
                    SpecialtyComboBox.Items.Clear();
                    foreach (var spec in allSpecializations)
                        SpecialtyComboBox.Items.Add(spec.spec_name);
                    if (SpecialtyComboBox.Items.Count > 0)
                        SpecialtyComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadGroupsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    groupsDict = context.Groups.ToDictionary(g => g.group_id, g => g.group_name);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadStudentsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    allStudents = context.Students.ToList();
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

        private void LoadStudentById(int id)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var student = context.Students.FirstOrDefault(s => s.student_id == id);
                    if (student != null)
                    {
                        selectedStudent = student;
                        LoadStudentData(student);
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

            string groupName = groupsDict.TryGetValue(student.group_id, out var name) ? name : "Не указана";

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
            string groupName = groupsDict.TryGetValue(student.group_id, out var name) ? name : "Не указана";
            GroupTextBox.Text = groupName;
            if (SpecialtyComboBox.Items.Count > 0)
                SpecialtyComboBox.SelectedIndex = 0;
            AdmissionDateTextBox.Text = student.admission_date.ToString("dd.MM.yyyy");
            if (student.graduation_date.HasValue)
                GraduationDateTextBox.Text = student.graduation_date.Value.ToString("dd.MM.yyyy");
            BirthDateTextBox.Text = student.birth_date.ToString("dd.MM.yyyy");
            PhoneTextBox.Text = student.phone;
            HomePhoneTextBox.Text = student.home_phone;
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
                SearchTextBox.Foreground = Brushes.White;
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
                (groupsDict.TryGetValue(s.group_id, out var groupName) && groupName.ToLower().Contains(searchText.ToLower())));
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

        private int? GetSelectedSpecializationId()
        {
            if (SpecialtyComboBox.SelectedItem != null)
            {
                var spec = allSpecializations.FirstOrDefault(s => s.spec_name == SpecialtyComboBox.SelectedItem.ToString());
                return spec?.specialization_id;
            }
            return null;
        }

        private int GetOrCreateGroupId(GenioStudentsEntities context, string groupName)
        {
            var existing = context.Groups.FirstOrDefault(g => g.group_name == groupName);
            if (existing != null)
                return existing.group_id;

            var newGroup = new Group { group_name = groupName, specialization_id = 1 };
            context.Groups.Add(newGroup);
            context.SaveChanges();
            return newGroup.group_id;
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                if (cameFromAddEditOlimp)
                    mainWindow.LoadPage("AddEditOlimp");
                else if (cameFromStudentsPage)
                    mainWindow.LoadPage("Students");
                else
                    mainWindow.LoadPage("Olympiads");
            }
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            // ВРЕМЕННО ОТКЛЮЧЕНО: сохранение студентов не работает из-за проблем с моделью
            CustomMessageBox.Show("Функция сохранения временно отключена. Ведутся технические работы.",
                "Информация", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

            /* ОРИГИНАЛЬНЫЙ КОД СОХРАНЕНИЯ ВРЕМЕННО ЗАКОММЕНТИРОВАН
            if (string.IsNullOrWhiteSpace(FullNameTextBox.Text)) 
            { 
                CustomMessageBox.Show("Введите ФИО учащегося", "Ошибка", 
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning); 
                FullNameTextBox.Focus(); 
                return; 
            }
            if (string.IsNullOrWhiteSpace(GroupTextBox.Text)) 
            { 
                CustomMessageBox.Show("Введите группу учащегося", "Ошибка", 
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning); 
                GroupTextBox.Focus(); 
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
            
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    string groupName = GroupTextBox.Text.Trim().ToUpper();
                    int groupId = GetOrCreateGroupId(context, groupName);
                    SplitFullName(FullNameTextBox.Text, out string lastName, out string firstName, out string middleName);
                    DateTime? graduationDate = DateTime.TryParse(GraduationDateTextBox.Text, out DateTime gd) ? gd : (DateTime?)null;
                    
                    if (isEditMode && selectedStudent != null)
                    {
                        selectedStudent.last_name = lastName;
                        selectedStudent.first_name = firstName;
                        selectedStudent.middle_name = middleName;
                        selectedStudent.birth_date = DateTime.Parse(BirthDateTextBox.Text);
                        selectedStudent.phone = PhoneTextBox.Text;
                        selectedStudent.home_phone = HomePhoneTextBox.Text;
                        selectedStudent.admission_date = DateTime.Parse(AdmissionDateTextBox.Text);
                        selectedStudent.graduation_date = graduationDate;
                        selectedStudent.course_number = GetSelectedCourse();
                        selectedStudent.group_id = groupId;
                        
                        context.Entry(selectedStudent).State = System.Data.Entity.EntityState.Modified;
                        context.SaveChanges();
                        
                        CustomMessageBox.Show("Изменения сохранены", "Сохранение", 
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                    }
                    else
                    {
                        var newStudent = new Student
                        {
                            last_name = lastName,
                            first_name = firstName,
                            middle_name = middleName,
                            birth_date = DateTime.Parse(BirthDateTextBox.Text),
                            phone = PhoneTextBox.Text,
                            home_phone = HomePhoneTextBox.Text,
                            admission_date = DateTime.Parse(AdmissionDateTextBox.Text),
                            graduation_date = graduationDate,
                            course_number = GetSelectedCourse(),
                            group_id = groupId
                        };
                        context.Students.Add(newStudent);
                        context.SaveChanges();
                        
                        CustomMessageBox.Show("Новый учащийся добавлен", "Добавление", 
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                    }
                }
                
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    if (cameFromAddEditOlimp) 
                        mainWindow.LoadPage("AddEditOlimp");
                    else if (cameFromStudentsPage) 
                        mainWindow.LoadPage("Students");
                    else 
                        mainWindow.LoadPage("Olympiads");
                }
            }
            catch (Exception ex) 
            { 
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка", 
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error); 
            }
            */
        }

        private void ClearDeleteButton_Click(object sender, RoutedEventArgs e)
        {
            // ВРЕМЕННО ОТКЛЮЧЕНО: удаление студентов не работает из-за проблем с моделью
            CustomMessageBox.Show("Функция удаления временно отключена. Ведутся технические работы.",
                "Информация", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

            /* ОРИГИНАЛЬНЫЙ КОД УДАЛЕНИЯ ВРЕМЕННО ЗАКОММЕНТИРОВАН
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
                            var studentToDelete = context.Students.Find(selectedStudent.student_id);
                            if (studentToDelete != null)
                            {
                                context.Students.Remove(studentToDelete);
                                context.SaveChanges();
                            }
                            selectedStudent = null; 
                            LoadStudentsFromDatabase(); 
                            ClearForm(); 
                            CustomMessageBox.Show("Учащийся удален", "Удаление", 
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information); 
                        } 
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
            */
        }

        private void ClearForm()
        {
            FullNameTextBox.Text = "";
            Course1Radio.IsChecked = true;
            GroupTextBox.Text = "";
            if (SpecialtyComboBox.Items.Count > 0)
                SpecialtyComboBox.SelectedIndex = 0;
            SetDefaultDates();
            PhoneTextBox.Text = "";
            HomePhoneTextBox.Text = "";
        }

        private void FullNameTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
                GroupTextBox.Focus();
        }

        private void GroupTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
                SpecialtyComboBox.Focus();
        }
    }
}