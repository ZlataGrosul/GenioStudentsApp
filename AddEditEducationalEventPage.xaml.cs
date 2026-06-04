using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data.Entity;
using System.Data.Entity.Core.Objects;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace GenioStudentsApp
{
    public class TempEducationalEventData
    {
        public string EventName { get; set; }
        public string EventDate { get; set; }
        public string Nominations { get; set; }
        public int EventTypeId { get; set; }
        public List<TempParticipant> Participants { get; set; }
        public List<int> SelectedEmployeeIds { get; set; }

        public TempEducationalEventData()
        {
            Participants = new List<TempParticipant>();
            SelectedEmployeeIds = new List<int>();
        }
    }

    public partial class AddEditEducationalEventPage : Page
    {
        private bool isEditMode = false;
        private int eventId = 0;
        private List<Student> allStudents = new List<Student>();
        private ObservableCollection<StudentEvent> studentParticipations = new ObservableCollection<StudentEvent>();
        private List<EventType> eventTypes = new List<EventType>();
        private List<Employee> allEmployees = new List<Employee>();
        private ObservableCollection<Employee> selectedEmployees = new ObservableCollection<Employee>();
        private Event currentEvent = null;
        private TextBox currentDateTextBox = null;
        private Student selectedStudentForResult = null;
        private static TempEducationalEventData tempData = new TempEducationalEventData();
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();
        private int educationalEventTypeId = 0;
        private bool isProcessingOperation = false; // Флаг для предотвращения одновременных операций

        private string originalEventName = "";
        private string originalEventDate = "";
        private int originalEventTypeId = 0;
        private string originalNominations = "";
        private List<int> originalEmployeeIds = new List<int>();
        private List<int> originalParticipantIds = new List<int>();

        public AddEditEducationalEventPage()
        {
            InitializeComponent();
            Loaded += AddEditEducationalEventPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;

            EventNameTextBox.TextChanged += OnDataChanged;
            EventDateTextBox.TextChanged += OnDataChanged;
            EventNominationsTextBox.TextChanged += OnDataChanged;
            EventTypeComboBox.SelectionChanged += OnDataChanged;
            StudentResultTextBox.TextChanged += OnStudentResultTextChanged;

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
                    if (DeleteButton.IsEnabled)
                        DeleteButton_Click(null, null);
                }));
            };
        }

        public AddEditEducationalEventPage(int eventId) : this()
        {
            this.eventId = eventId;
            this.isEditMode = true;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                LoadAllStudents();
                LoadAllEmployees();
                foreach (var participation in studentParticipations)
                {
                    UpdateParticipantCard(participation);
                }
                RefreshSelectedEmployeesList();
                UpdateResultFieldValidation();
            });
        }

        private void OnDataChanged(object sender, EventArgs e)
        {
            UpdateSaveButtonState();
        }

        private void OnStudentResultTextChanged(object sender, TextChangedEventArgs e)
        {
            UpdateResultFieldValidation();
            UpdateSaveButtonState();
        }

        private void UpdateResultFieldValidation()
        {
            Dispatcher.Invoke(() =>
            {
                bool hasSelectedStudent = selectedStudentForResult != null;
                bool hasExistingResult = studentParticipations.Any(sp => sp.student_id == selectedStudentForResult?.student_id);
                bool resultIsEmpty = string.IsNullOrWhiteSpace(StudentResultTextBox.Text);

                bool needsValidation = hasSelectedStudent && !hasExistingResult && resultIsEmpty;

                if (ResultBorder != null)
                {
                    if (needsValidation)
                    {
                        ResultBorder.BorderBrush = new SolidColorBrush(Color.FromRgb(97, 85, 245));
                        ResultBorder.BorderThickness = new Thickness(2);
                    }
                    else
                    {
                        ResultBorder.BorderBrush = Brushes.Transparent;
                        ResultBorder.BorderThickness = new Thickness(2);
                    }
                }

                if (ResultValidationText != null)
                {
                    if (needsValidation)
                    {
                        ResultValidationText.Text = "Заполните результат участия этого учащегося";
                        ResultValidationText.Visibility = Visibility.Visible;
                    }
                    else
                    {
                        ResultValidationText.Visibility = Visibility.Collapsed;
                    }
                }
            });
        }

        private void UpdateSaveButtonState()
        {
            if (!isEditMode)
            {
                SaveButton.IsEnabled = true;
                return;
            }

            bool hasChanges = false;

            if (EventNameTextBox.Text != originalEventName)
                hasChanges = true;

            if (EventDateTextBox.Text != originalEventDate)
                hasChanges = true;

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            int currentTypeId = typeItem?.Tag != null ? (int)typeItem.Tag : 0;
            if (currentTypeId != originalEventTypeId)
                hasChanges = true;

            if (EventNominationsTextBox.Text != originalNominations)
                hasChanges = true;

            var currentEmployeeIds = selectedEmployees.Select(e => e.employee_id).ToList();
            if (!currentEmployeeIds.SequenceEqual(originalEmployeeIds))
                hasChanges = true;

            var currentParticipantIds = studentParticipations.Select(p => p.student_id).ToList();
            if (!currentParticipantIds.SequenceEqual(originalParticipantIds))
                hasChanges = true;
            else
            {
                foreach (var participation in studentParticipations)
                {
                    var originalParticipation = studentParticipations.FirstOrDefault(p => p.student_id == participation.student_id);
                    if (originalParticipation != null && originalParticipation.result != participation.result)
                    {
                        hasChanges = true;
                        break;
                    }
                }
            }

            SaveButton.IsEnabled = hasChanges;
        }

        private void AddEditEducationalEventPage_Loaded(object sender, RoutedEventArgs e)
        {
            LoadDataFromDatabase();

            if (isEditMode && eventId > 0)
            {
                DeleteButton.IsEnabled = true;
                LoadEventData(eventId);
                LoadSelectedStudentsForEvent(eventId);
                LoadSelectedEmployeesForEvent(eventId);
                SaveOriginalValues();
            }
            else
            {
                DeleteButton.IsEnabled = false;
                LoadTempData();
                SaveButton.IsEnabled = true;
            }

            StudentSearchTextBox.Text = "Поиск...";
            StudentSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));

            StudentSearchTextBox.GotFocus += StudentSearchTextBox_GotFocus;
            StudentSearchTextBox.LostFocus += StudentSearchTextBox_LostFocus;
            StudentSearchTextBox.TextChanged += StudentSearchTextBox_TextChanged;

            EmployeeComboBox.SelectionChanged += EmployeeComboBox_SelectionChanged;
            RefreshSelectedEmployeesList();
        }

        private void SaveOriginalValues()
        {
            originalEventName = EventNameTextBox.Text;
            originalEventDate = EventDateTextBox.Text;

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            originalEventTypeId = typeItem?.Tag != null ? (int)typeItem.Tag : 0;

            originalNominations = EventNominationsTextBox.Text;

            originalEmployeeIds = selectedEmployees.Select(e => e.employee_id).ToList();
            originalParticipantIds = studentParticipations.Select(p => p.student_id).ToList();
        }

        private void SaveTempData()
        {
            tempData.EventName = EventNameTextBox.Text;
            tempData.EventDate = EventDateTextBox.Text;
            tempData.Nominations = EventNominationsTextBox.Text;

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            if (typeItem != null && typeItem.Tag != null)
                tempData.EventTypeId = (int)typeItem.Tag;

            tempData.Participants.Clear();
            foreach (var participation in studentParticipations)
            {
                if (participation.Student != null)
                {
                    string groupName = GetGroupName(participation.Student);
                    tempData.Participants.Add(new TempParticipant
                    {
                        StudentId = participation.student_id,
                        FullName = participation.Student.last_name + " " + participation.Student.first_name + " " + participation.Student.middle_name,
                        Group = groupName,
                        Result = participation.result
                    });
                }
            }

            tempData.SelectedEmployeeIds.Clear();
            foreach (var employee in selectedEmployees)
            {
                tempData.SelectedEmployeeIds.Add(employee.employee_id);
            }
        }

        private void LoadTempData()
        {
            EventNameTextBox.Text = tempData.EventName;
            EventDateTextBox.Text = tempData.EventDate;
            EventNominationsTextBox.Text = tempData.Nominations;

            if (tempData.EventTypeId > 0)
            {
                foreach (ComboBoxItem item in EventTypeComboBox.Items)
                {
                    if (item.Tag != null && (int)item.Tag == tempData.EventTypeId)
                    {
                        EventTypeComboBox.SelectedItem = item;
                        break;
                    }
                }
            }

            studentParticipations.Clear();
            ParticipantResultsPanel.Children.Clear();

            foreach (var tempParticipant in tempData.Participants)
            {
                var student = allStudents.FirstOrDefault(s => s.student_id == tempParticipant.StudentId);
                if (student != null)
                {
                    var participation = new StudentEvent
                    {
                        student_id = student.student_id,
                        Student = student,
                        result = tempParticipant.Result
                    };
                    studentParticipations.Add(participation);
                    CreateParticipantCard(participation);
                }
            }

            selectedEmployees.Clear();
            foreach (int empId in tempData.SelectedEmployeeIds)
            {
                var employee = allEmployees.FirstOrDefault(e => e.employee_id == empId);
                if (employee != null)
                {
                    selectedEmployees.Add(employee);
                }
            }
            RefreshSelectedEmployeesList();

            LoadAllStudents();
            LoadAllEmployees();
        }

        private void ClearTempData()
        {
            tempData = new TempEducationalEventData();
        }

        private void ResetStudentSearch()
        {
            StudentSearchTextBox.Text = "Поиск...";
            StudentSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
            LoadAllStudents();
        }

        private void LoadDataFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var groups = context.Groups.ToList();
                    groupsDict = groups.ToDictionary(g => g.group_id, g => g.group_name);

                    allStudents = context.Students.ToList();

                    var eventTypesResult = context.usp_EventTypes_GetAll();
                    eventTypes = eventTypesResult.Select(et => new EventType
                    {
                        event_type_id = et.event_type_id,
                        type_name = et.type_name
                    }).ToList();

                    EventTypeComboBox.Items.Clear();
                    foreach (var type in eventTypes)
                    {
                        EventTypeComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = type.type_name,
                            Tag = type.event_type_id
                        });
                        if (type.type_name.Contains("Воспитательная"))
                        {
                            educationalEventTypeId = type.event_type_id;
                        }
                    }

                    foreach (ComboBoxItem item in EventTypeComboBox.Items)
                    {
                        if (item.Tag != null && (int)item.Tag == educationalEventTypeId)
                        {
                            EventTypeComboBox.SelectedItem = item;
                            break;
                        }
                    }

                    LoadAllEmployees();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadAllEmployees()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var employeesResult = context.usp_Employees_GetAll().ToList();
                    allEmployees = employeesResult.Select(e => new Employee
                    {
                        employee_id = e.employee_id,
                        last_name = e.last_name,
                        first_name = e.first_name,
                        middle_name = e.middle_name,
                        phone = e.phone
                    }).ToList();

                    EmployeeComboBox.Items.Clear();
                    EmployeeComboBox.Items.Add(new ComboBoxItem { Content = "-- Выберите ответственного --", Tag = -1 });

                    foreach (var employee in allEmployees)
                    {
                        string fullName = employee.last_name + " " + employee.first_name;
                        if (!string.IsNullOrEmpty(employee.middle_name))
                            fullName += " " + employee.middle_name;

                        EmployeeComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = fullName,
                            Tag = employee.employee_id
                        });
                    }
                    EmployeeComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки сотрудников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadAllStudents()
        {
            StudentsList.Children.Clear();
            foreach (var student in allStudents)
            {
                CreateStudentItem(student);
            }
        }

        private string GetGroupName(Student student)
        {
            if (student == null) return "Не указана";
            if (groupsDict.TryGetValue(student.group_id, out string groupName))
                return groupName;
            return "Не указана";
        }

        private void CreateStudentItem(Student student)
        {
            bool isParticipant = studentParticipations.Any(sp => sp.student_id == student.student_id);

            var border = new Border();
            if (isParticipant)
                border.Style = (Style)FindResource("SelectedStudentItemStyle");
            else
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            string groupName = GetGroupName(student);
            var textBlock = new TextBlock
            {
                Text = student.last_name + " " + student.first_name + " " + student.middle_name + " - " + groupName,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 10, 0)
            };

            var button = new Button
            {
                Width = 27,
                Height = 27,
                Tag = student,
                Margin = new Thickness(0, 0, 5, 0)
            };

            var image = new Image
            {
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };

            if (isParticipant)
            {
                button.Style = (Style)FindResource("DeleteListItemButtonStyle");
                image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                button.ToolTip = "Удалить из участников";
            }
            else
            {
                button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
                button.ToolTip = "Добавить к участникам";
            }

            button.Content = image;
            button.Click += StudentSelectionButton_Click;

            Grid.SetColumn(textBlock, 0);
            Grid.SetColumn(button, 1);
            grid.Children.Add(textBlock);
            grid.Children.Add(button);

            border.Child = grid;
            border.Tag = student;
            border.MouseLeftButtonDown += (s, e) => StudentItem_MouseLeftButtonDown(s, e, student);

            StudentsList.Children.Add(border);
        }

        private void StudentSelectionButton_Click(object sender, RoutedEventArgs e)
        {
            // Защита от множественных одновременных кликов
            if (isProcessingOperation) return;
            isProcessingOperation = true;

            try
            {
                var button = sender as Button;
                if (button != null && button.Tag is Student student)
                {
                    var participation = studentParticipations.FirstOrDefault(sp => sp.student_id == student.student_id);

                    if (participation != null)
                    {
                        studentParticipations.Remove(participation);
                        RemoveParticipantCard(student.student_id);

                        if (selectedStudentForResult != null && selectedStudentForResult.student_id == student.student_id)
                        {
                            selectedStudentForResult = null;
                            StudentResultTextBox.Text = "";
                            StudentResultTextBox.IsEnabled = false;
                            AddResultButton.IsEnabled = false;
                            UpdateResultFieldValidation();
                        }
                        UpdateStudentItem(student, false);
                    }
                    else
                    {
                        // Проверка на дублирование участника перед добавлением
                        bool alreadyExists = studentParticipations.Any(sp => sp.student_id == student.student_id);
                        if (alreadyExists)
                        {
                            CustomMessageBox.Show("Этот учащийся уже добавлен в список участников", "Предупреждение",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                            return;
                        }

                        selectedStudentForResult = student;
                        StudentResultTextBox.IsEnabled = true;
                        StudentResultTextBox.Text = "";
                        AddResultButton.IsEnabled = true;
                        UpdateAllStudentItemsSelection();
                        UpdateResultFieldValidation();
                    }

                    e.Handled = true;
                    SaveTempData();
                    UpdateSaveButtonState();
                }
            }
            finally
            {
                isProcessingOperation = false;
            }
        }

        private void StudentItem_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e, Student student)
        {
            var participation = studentParticipations.FirstOrDefault(sp => sp.student_id == student.student_id);

            if (participation != null)
            {
                StudentResultTextBox.Text = participation.result;
                StudentResultTextBox.IsEnabled = true;
                AddResultButton.IsEnabled = true;
                selectedStudentForResult = student;
                UpdateAllStudentItemsSelection();
            }
            else
            {
                selectedStudentForResult = student;
                StudentResultTextBox.IsEnabled = true;
                StudentResultTextBox.Text = "";
                AddResultButton.IsEnabled = true;
                UpdateAllStudentItemsSelection();
            }
            UpdateResultFieldValidation();
        }

        private void UpdateAllStudentItemsSelection()
        {
            foreach (var child in StudentsList.Children)
            {
                if (child is Border border && border.Child is Grid grid)
                {
                    var student = border.Tag as Student;
                    if (student != null)
                    {
                        bool isParticipant = studentParticipations.Any(sp => sp.student_id == student.student_id);
                        bool isSelected = selectedStudentForResult != null &&
                                        selectedStudentForResult.student_id == student.student_id;

                        if (isParticipant || isSelected)
                            border.Style = (Style)FindResource("SelectedStudentItemStyle");
                        else
                            border.Style = (Style)FindResource("UnselectedStudentItemStyle");

                        var button = FindButtonInGrid(grid);
                        if (button != null)
                        {
                            var image = button.Content as Image;
                            if (image != null)
                            {
                                if (isParticipant)
                                {
                                    button.Style = (Style)FindResource("DeleteListItemButtonStyle");
                                    image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
                                    button.ToolTip = "Добавить к участникам";
                                }
                            }
                        }
                    }
                }
            }
        }

        private Button FindButtonInGrid(Grid grid)
        {
            foreach (var child in grid.Children)
            {
                if (child is Button button && Grid.GetColumn(button) == 1)
                    return button;
            }
            return null;
        }

        private void UpdateStudentItem(Student student, bool isParticipant)
        {
            foreach (var child in StudentsList.Children)
            {
                if (child is Border border && border.Tag is Student stud && stud.student_id == student.student_id)
                {
                    if (isParticipant)
                        border.Style = (Style)FindResource("SelectedStudentItemStyle");
                    else
                        border.Style = (Style)FindResource("UnselectedStudentItemStyle");

                    if (border.Child is Grid grid)
                    {
                        var button = FindButtonInGrid(grid);
                        if (button != null)
                        {
                            var image = button.Content as Image;
                            if (image != null)
                            {
                                if (isParticipant)
                                {
                                    button.Style = (Style)FindResource("DeleteListItemButtonStyle");
                                    image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
                                    button.ToolTip = "Добавить к участникам";
                                }
                            }
                        }
                    }
                    break;
                }
            }
        }

        private void AddResultButton_Click(object sender, RoutedEventArgs e)
        {
            // Защита от множественных одновременных кликов
            if (isProcessingOperation) return;
            isProcessingOperation = true;

            try
            {
                if (selectedStudentForResult == null || string.IsNullOrWhiteSpace(StudentResultTextBox.Text))
                {
                    CustomMessageBox.Show("Выберите учащегося и введите результат", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    return;
                }

                // Проверка на дублирование - убеждаемся, что студент не был добавлен в другом потоке
                var existingParticipation = studentParticipations.FirstOrDefault(sp => sp.student_id == selectedStudentForResult.student_id);

                if (existingParticipation != null)
                {
                    existingParticipation.result = StudentResultTextBox.Text;
                    UpdateParticipantCard(existingParticipation);
                }
                else
                {
                    // Финальная проверка перед добавлением
                    bool alreadyExists = studentParticipations.Any(sp => sp.student_id == selectedStudentForResult.student_id);
                    if (alreadyExists)
                    {
                        CustomMessageBox.Show("Этот учащийся уже добавлен в список участников", "Предупреждение",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }

                    var participation = new StudentEvent
                    {
                        student_id = selectedStudentForResult.student_id,
                        Student = selectedStudentForResult,
                        result = StudentResultTextBox.Text
                    };
                    studentParticipations.Add(participation);
                    CreateParticipantCard(participation);
                    UpdateStudentItem(selectedStudentForResult, true);
                }

                selectedStudentForResult = null;
                StudentResultTextBox.Text = "";
                StudentResultTextBox.IsEnabled = false;
                AddResultButton.IsEnabled = false;
                UpdateAllStudentItemsSelection();
                UpdateResultFieldValidation();
                SaveTempData();
                UpdateSaveButtonState();
            }
            finally
            {
                isProcessingOperation = false;
            }
        }

        private string GetShortName(Student student)
        {
            if (student == null) return "";

            string lastName = student.last_name ?? "";
            string firstName = student.first_name ?? "";
            string middleName = student.middle_name ?? "";

            string firstNameInitial = !string.IsNullOrEmpty(firstName) ? firstName[0].ToString() + "." : "";
            string middleNameInitial = !string.IsNullOrEmpty(middleName) ? middleName[0].ToString() + "." : "";

            if (!string.IsNullOrEmpty(middleName))
                return lastName + " " + firstNameInitial + middleNameInitial;
            else if (!string.IsNullOrEmpty(firstName))
                return lastName + " " + firstNameInitial;
            else
                return lastName;
        }

        private void CreateParticipantCard(StudentEvent participation)
        {
            var border = new Border { Style = (Style)FindResource("ParticipantResultItemStyle") };
            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var mainStackPanel = new StackPanel { Orientation = Orientation.Vertical };

            var resultTextBlock = new TextBlock
            {
                Text = participation.result,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 14,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 2)
            };

            string shortName = "";
            if (participation.Student != null)
            {
                shortName = GetShortName(participation.Student);
            }
            else
            {
                var student = allStudents.FirstOrDefault(s => s.student_id == participation.student_id);
                if (student != null)
                {
                    shortName = GetShortName(student);
                    participation.Student = student;
                }
            }

            var studentTextBlock = new TextBlock
            {
                Text = shortName,
                Foreground = new SolidColorBrush(Color.FromArgb(255, 155, 155, 255)),
                FontSize = 12,
                FontStyle = FontStyles.Italic
            };

            mainStackPanel.Children.Add(resultTextBlock);
            mainStackPanel.Children.Add(studentTextBlock);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteButtonStyle"),
                Tag = participation.student_id,
                Margin = new Thickness(10, 0, 0, 0),
                ToolTip = "Удалить результат"
            };

            var deleteImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                Width = 15,
                Height = 15,
                Stretch = Stretch.Uniform
            };

            deleteButton.Content = deleteImage;
            deleteButton.Click += DeleteParticipantButton_Click;

            Grid.SetColumn(mainStackPanel, 0);
            Grid.SetColumn(deleteButton, 1);
            grid.Children.Add(mainStackPanel);
            grid.Children.Add(deleteButton);

            border.Child = grid;
            border.Tag = participation.student_id;
            ParticipantResultsPanel.Children.Add(border);
        }

        private void UpdateParticipantCard(StudentEvent participation)
        {
            // Защита от NullReferenceException
            if (participation == null) return;

            foreach (var child in ParticipantResultsPanel.Children)
            {
                if (child is Border border && border.Tag is int studentId && studentId == participation.student_id)
                {
                    // Проверка всех элементов перед доступом
                    if (border?.Child is Grid grid && grid.Children.Count > 0)
                    {
                        var firstChild = grid.Children[0];
                        if (firstChild is StackPanel stackPanel && stackPanel.Children.Count > 0)
                        {
                            var resultTextBlock = stackPanel.Children[0] as TextBlock;
                            if (resultTextBlock != null && participation.result != null)
                            {
                                resultTextBlock.Text = participation.result;
                            }
                        }
                    }
                    break;
                }
            }
        }

        private void RemoveParticipantCard(int studentId)
        {
            foreach (var child in ParticipantResultsPanel.Children)
            {
                if (child is Border border && border.Tag is int id && id == studentId)
                {
                    ParticipantResultsPanel.Children.Remove(border);
                    break;
                }
            }
        }

        private void DeleteParticipantButton_Click(object sender, RoutedEventArgs e)
        {
            // Защита от множественных одновременных кликов
            if (isProcessingOperation) return;
            isProcessingOperation = true;

            try
            {
                var button = sender as Button;
                if (button != null && button.Tag is int studentId)
                {
                    // Находим участие по ID, а не по ссылке, чтобы избежать проблем с синхронизацией
                    var participation = studentParticipations.FirstOrDefault(sp => sp.student_id == studentId);
                    if (participation != null)
                    {
                        // Сохраняем ID перед удалением
                        int removedStudentId = participation.student_id;
                        studentParticipations.Remove(participation);
                        RemoveParticipantCard(removedStudentId);

                        var student = allStudents.FirstOrDefault(s => s.student_id == removedStudentId);
                        if (student != null)
                            UpdateStudentItem(student, false);

                        if (selectedStudentForResult != null && selectedStudentForResult.student_id == removedStudentId)
                        {
                            selectedStudentForResult = null;
                            StudentResultTextBox.Text = "";
                            StudentResultTextBox.IsEnabled = false;
                            AddResultButton.IsEnabled = false;
                            UpdateResultFieldValidation();
                        }
                        SaveTempData();
                        UpdateSaveButtonState();
                    }
                }
            }
            finally
            {
                isProcessingOperation = false;
            }
        }
        private void LoadEventData(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Events_GetByIdWithType(eventId).FirstOrDefault();

                    if (result != null)
                    {
                        currentEvent = new Event
                        {
                            event_id = result.event_id,
                            event_name = result.event_name,
                            event_date = result.event_date,
                            event_type_id = result.event_type_id,
                            event_level = result.event_level,
                            event_location = result.event_location,
                            nominations = result.nominations,
                            is_group_event = result.is_group_event,
                            EventType = new EventType { type_name = result.type_name }
                        };

                        EventDateTextBox.Text = currentEvent.event_date.ToString("dd.MM.yyyy");
                        EventNameTextBox.Text = currentEvent.event_name;

                        var typeIndex = GetEventTypeIndex(currentEvent.event_type_id);
                        if (typeIndex >= 0)
                            EventTypeComboBox.SelectedIndex = typeIndex;

                        EventNominationsTextBox.Text = currentEvent.nominations;
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных воспитательной работы: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadSelectedStudentsForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_StudentEvents_GetByEventForEdit(eventId);

                    studentParticipations.Clear();
                    ParticipantResultsPanel.Children.Clear();

                    foreach (var part in result)
                    {
                        var student = allStudents.FirstOrDefault(s => s.student_id == part.student_id);
                        if (student == null)
                        {
                            student = new Student
                            {
                                student_id = part.student_id,
                                last_name = part.last_name,
                                first_name = part.first_name,
                                middle_name = part.middle_name,
                                group_id = part.group_id,
                                birth_date = part.birth_date,
                                phone = part.phone,
                                home_phone = part.home_phone,
                                admission_date = part.admission_date,
                                graduation_date = part.graduation_date,
                                course_number = part.course_number
                            };
                        }

                        var participation = new StudentEvent
                        {
                            participation_id = part.participation_id,
                            student_id = part.student_id,
                            event_id = eventId,
                            result = part.result,
                            Student = student
                        };
                        studentParticipations.Add(participation);
                        CreateParticipantCard(participation);
                    }
                    LoadAllStudents();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки участников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadSelectedEmployeesForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_EmployeeEvents_GetByEventWithDetails(eventId);

                    selectedEmployees.Clear();
                    foreach (var emp in result)
                    {
                        var employee = allEmployees.FirstOrDefault(e => e.employee_id == emp.employee_id);
                        if (employee == null)
                        {
                            employee = new Employee
                            {
                                employee_id = emp.employee_id,
                                last_name = emp.last_name,
                                first_name = emp.first_name,
                                middle_name = emp.middle_name,
                                phone = emp.phone
                            };
                            allEmployees.Add(employee);
                        }
                        selectedEmployees.Add(employee);
                    }
                    RefreshSelectedEmployeesList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки ответственных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void RefreshSelectedEmployeesList()
        {
            SelectedEmployeesPanel.Children.Clear();

            foreach (var employee in selectedEmployees)
            {
                string fullName = employee.last_name + " " + employee.first_name;
                if (!string.IsNullOrEmpty(employee.middle_name))
                    fullName += " " + employee.middle_name;

                var border = new Border
                {
                    Style = (Style)FindResource("ParticipantResultItemStyle"),
                    Margin = new Thickness(0, 0, 0, 5)
                };

                var grid = new Grid();
                grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
                grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

                var textBlock = new TextBlock
                {
                    Text = fullName,
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 12,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(5, 5, 5, 5)
                };

                var deleteButton = new Button
                {
                    Style = (Style)FindResource("DeleteListItemButtonStyle"),
                    Width = 27,
                    Height = 27,
                    Tag = employee,
                    Margin = new Thickness(5, 0, 5, 0),
                    ToolTip = "Удалить ответственного"
                };

                var deleteImage = new Image
                {
                    Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                    Width = 15,
                    Height = 15,
                    Stretch = Stretch.Uniform
                };

                deleteButton.Content = deleteImage;
                deleteButton.Click += RemoveEmployeeButton_Click;

                Grid.SetColumn(textBlock, 0);
                Grid.SetColumn(deleteButton, 1);
                grid.Children.Add(textBlock);
                grid.Children.Add(deleteButton);

                border.Child = grid;
                SelectedEmployeesPanel.Children.Add(border);
            }
        }

        private void RemoveEmployeeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Employee employee)
            {
                selectedEmployees.Remove(employee);
                RefreshSelectedEmployeesList();
                SaveTempData();
                UpdateSaveButtonState();
            }
        }

        private void EmployeeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (EmployeeComboBox.SelectedItem is ComboBoxItem selectedItem && selectedItem.Tag is int employeeId && employeeId > 0)
            {
                if (!selectedEmployees.Any(emp => emp.employee_id == employeeId))
                {
                    var employee = allEmployees.FirstOrDefault(emp => emp.employee_id == employeeId);
                    if (employee != null && selectedEmployees.Count < 5)
                    {
                        selectedEmployees.Add(employee);
                        RefreshSelectedEmployeesList();
                        SaveTempData();
                        UpdateSaveButtonState();
                    }
                    else if (selectedEmployees.Count >= 5)
                    {
                        CustomMessageBox.Show("Можно выбрать не более 5 ответственных", "Предупреждение",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    }
                }
                EmployeeComboBox.SelectedIndex = 0;
            }
        }

        private int GetEventTypeIndex(int typeId)
        {
            for (int i = 0; i < EventTypeComboBox.Items.Count; i++)
            {
                var item = EventTypeComboBox.Items[i] as ComboBoxItem;
                if (item != null && (int)item.Tag == typeId)
                    return i;
            }
            return -1;
        }

        private void EventDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = EventDateTextBox;
            ShowDatePicker(DateTime.Now);
        }

        private void ShowDatePicker(DateTime initialDate)
        {
            DatePickerCalendar.SelectedDate = initialDate;
            DatePickerCalendar.DisplayDate = initialDate;
            DatePickerPopup.PlacementTarget = EventDateButton;
            DatePickerPopup.IsOpen = true;
        }

        private void DatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DatePickerCalendar.SelectedDate.HasValue && currentDateTextBox != null)
            {
                var selectedDate = DatePickerCalendar.SelectedDate.Value;
                currentDateTextBox.Text = selectedDate.ToString("dd.MM.yyyy");
                DatePickerPopup.IsOpen = false;
                SaveTempData();
                UpdateSaveButtonState();
            }
        }

        private void StudentSearchTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (StudentSearchTextBox.Text == "Поиск...")
            {
                StudentSearchTextBox.Text = "";
            }
        }

        private void StudentSearchTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(StudentSearchTextBox.Text))
            {
                StudentSearchTextBox.Text = "Поиск...";
                StudentSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
                LoadAllStudents();
            }
            else
            {
                FilterStudents(StudentSearchTextBox.Text);
            }
        }

        private void StudentSearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(StudentSearchTextBox.Text) &&
                StudentSearchTextBox.Text != "Поиск...")
            {
                FilterStudents(StudentSearchTextBox.Text);
            }
            else if (string.IsNullOrWhiteSpace(StudentSearchTextBox.Text))
            {
                LoadAllStudents();
            }
        }

        private void FilterStudents(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText) || searchText == "Поиск...")
            {
                LoadAllStudents();
                return;
            }

            StudentsList.Children.Clear();

            var filteredStudents = allStudents.Where(s =>
                s.last_name.ToLower().Contains(searchText.ToLower()) ||
                s.first_name.ToLower().Contains(searchText.ToLower()) ||
                s.middle_name.ToLower().Contains(searchText.ToLower()) ||
                GetGroupName(s).ToLower().Contains(searchText.ToLower())
            ).ToList();

            foreach (var student in filteredStudents)
            {
                CreateStudentItem(student);
            }

            if (filteredStudents.Count == 0)
            {
                var messageBorder = new Border
                {
                    Style = (Style)FindResource("UnselectedStudentItemStyle"),
                    Margin = new Thickness(0, 10, 0, 0),
                    Height = 40
                };
                var textBlock = new TextBlock
                {
                    Text = "По запросу \"" + searchText + "\" ничего не найдено",
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 12,
                    FontStyle = FontStyles.Italic,
                    VerticalAlignment = VerticalAlignment.Center,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(10)
                };
                messageBorder.Child = textBlock;
                StudentsList.Children.Add(messageBorder);
            }
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            ClearTempData();
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
                mainWindow.LoadPage("EducationalEvents");
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(EventNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите название воспитательной работы", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                EventNameTextBox.Focus();
                return;
            }
            if (string.IsNullOrWhiteSpace(EventDateTextBox.Text))
            {
                CustomMessageBox.Show("Выберите дату воспитательной работы", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                int savedEventId = 0;
                using (var context = new GenioStudentsEntities())
                {
                    if (isEditMode && currentEvent != null)
                    {
                        savedEventId = SaveEditedEvent(context);
                    }
                    else
                    {
                        savedEventId = SaveNewEvent(context);
                    }
                }

                if (savedEventId > 0)
                {
                    ClearTempData();
                    CustomMessageBox.Show(
                        isEditMode ? "Изменения сохранены" : "Новая воспитательная работа добавлена",
                        isEditMode ? "Сохранение" : "Добавление",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }

                ResetStudentSearch();

                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                    mainWindow.LoadPage("EducationalEvents");
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private int SaveEditedEvent(GenioStudentsEntities context)
        {
            DateTime eventDate = DateTime.TryParse(EventDateTextBox.Text, out DateTime parsedDate) ? parsedDate : DateTime.Now;

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            int eventTypeId = typeItem != null && typeItem.Tag != null ? (int)typeItem.Tag : educationalEventTypeId;

            string eventName = EventNameTextBox.Text.Trim();
            string nominations = (EventNominationsTextBox.Text ?? "").Trim();

            context.usp_Events_Update(eventId, eventName, eventDate, eventTypeId, null, null, nominations, false);

            var oldParticipations = context.StudentEvents.Where(se => se.event_id == eventId).ToList();
            foreach (var participation in oldParticipations)
            {
                context.usp_StudentEvents_Delete(participation.participation_id);
            }

            foreach (var participation in studentParticipations)
            {
                ObjectParameter participationIdParam = new ObjectParameter("participation_id", typeof(int));
                context.usp_StudentEvents_Insert(participation.student_id, eventId, participation.result ?? "", participationIdParam);
            }

            var oldEmployeeAssignments = context.EmployeeEvents.Where(ee => ee.event_id == eventId).ToList();
            foreach (var assignment in oldEmployeeAssignments)
            {
                context.usp_EmployeeEvents_Delete(assignment.assignment_id);
            }

            foreach (var employee in selectedEmployees)
            {
                ObjectParameter assignmentIdParam = new ObjectParameter("assignment_id", typeof(int));
                context.usp_EmployeeEvents_Insert(employee.employee_id, eventId, assignmentIdParam);
            }

            context.SaveChanges();
            return eventId;
        }

        private int SaveNewEvent(GenioStudentsEntities context)
        {
            DateTime eventDate = DateTime.TryParse(EventDateTextBox.Text, out DateTime parsedDate) ? parsedDate : DateTime.Now;

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            int eventTypeId = typeItem != null && typeItem.Tag != null ? (int)typeItem.Tag : educationalEventTypeId;

            string eventName = EventNameTextBox.Text.Trim();
            string nominations = (EventNominationsTextBox.Text ?? "").Trim();

            ObjectParameter eventIdParam = new ObjectParameter("event_id", typeof(int));
            context.usp_Events_Insert(eventName, eventDate, eventTypeId, null, null, nominations, false, eventIdParam);

            int newEventId = (int)eventIdParam.Value;

            foreach (var participation in studentParticipations)
            {
                ObjectParameter participationIdParam = new ObjectParameter("participation_id", typeof(int));
                context.usp_StudentEvents_Insert(participation.student_id, newEventId, participation.result ?? "", participationIdParam);
            }

            foreach (var employee in selectedEmployees)
            {
                ObjectParameter assignmentIdParam = new ObjectParameter("assignment_id", typeof(int));
                context.usp_EmployeeEvents_Insert(employee.employee_id, newEventId, assignmentIdParam);
            }

            context.SaveChanges();
            return newEventId;
        }

        private void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            if (isEditMode && eventId > 0)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить эту воспитательную работу?",
                    "Подтверждение удаления",
                    CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_Events_Delete(eventId);
                            context.SaveChanges();
                        }
                        CustomMessageBox.Show("Воспитательная работа удалена", "Удаление",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        ClearTempData();
                        var mainWindow = Window.GetWindow(this) as MainWindow;
                        if (mainWindow != null)
                            mainWindow.LoadPage("EducationalEvents");
                    }
                    catch (Exception ex)
                    {
                        CustomMessageBox.Show("Ошибка удаления: " + ex.Message, "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    }
                }
            }
        }

        private void AddStudentButton_Click(object sender, RoutedEventArgs e)
        {
            SaveTempData();
            ResetStudentSearch();

            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                var page = new AddEditStudPage(false, "AddEditEducationalEvent");
                mainWindow.MainFrame.Navigate(page);
                mainWindow.LockMenu(true);
            }
        }
    }
}