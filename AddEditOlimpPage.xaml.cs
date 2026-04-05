using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Collections.ObjectModel;
using System.Data.Entity;

namespace GenioStudentsApp
{
    public class TempEventData
    {
        public string EventName { get; set; }
        public string EventDate { get; set; }
        public string EventLevel { get; set; }
        public int EventTypeId { get; set; }
        public string Nominations { get; set; }
        public string Location { get; set; }
        public List<TempParticipant> Participants { get; set; }

        public TempEventData()
        {
            Participants = new List<TempParticipant>();
        }
    }

    public class TempParticipant
    {
        public int StudentId { get; set; }
        public string FullName { get; set; }
        public string Group { get; set; }
        public string Result { get; set; }
    }

    public partial class AddEditOlimpPage : Page
    {
        private bool isEditMode = false;
        private int eventId = 0;
        private List<Student> allStudents = new List<Student>();
        private ObservableCollection<StudentEvent> studentParticipations = new ObservableCollection<StudentEvent>();
        private List<EventType> eventTypes = new List<EventType>();
        private Event currentEvent = null;
        private TextBox currentDateTextBox = null;
        private Student selectedStudentForResult = null;
        private static TempEventData tempData = new TempEventData();
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();

        public AddEditOlimpPage()
        {
            InitializeComponent();
            Loaded += AddEditOlimpPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        public AddEditOlimpPage(int eventId) : this()
        {
            this.eventId = eventId;
            this.isEditMode = true;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                LoadAllStudents();
                foreach (var participation in studentParticipations)
                {
                    UpdateParticipantCard(participation);
                }
            });
        }


        private void AddEditOlimpPage_Loaded(object sender, RoutedEventArgs e)
        {
            LoadDataFromDatabase();

            if (isEditMode && eventId > 0)
            {
                DeleteButton.IsEnabled = true;
                LoadEventData(eventId);
                LoadSelectedStudentsForEvent(eventId);
            }
            else
            {
                DeleteButton.IsEnabled = false;
                LoadTempData();
            }

            StudentSearchTextBox.Text = "Поиск...";
            StudentSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));

            StudentSearchTextBox.GotFocus += StudentSearchTextBox_GotFocus;
            StudentSearchTextBox.LostFocus += StudentSearchTextBox_LostFocus;
            StudentSearchTextBox.TextChanged += StudentSearchTextBox_TextChanged;
        }

        private void SaveTempData()
        {
            tempData.EventName = EventNameTextBox.Text;
            tempData.EventDate = EventDateTextBox.Text;
            tempData.Nominations = EventNominationsTextBox.Text;
            tempData.Location = EventLocationTextBox.Text;

            var levelItem = EventLevelComboBox.SelectedItem as ComboBoxItem;
            if (levelItem != null)
                tempData.EventLevel = levelItem.Content.ToString();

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
        }

        private void LoadTempData()
        {
            EventNameTextBox.Text = tempData.EventName;
            EventDateTextBox.Text = tempData.EventDate;
            EventNominationsTextBox.Text = tempData.Nominations;
            EventLocationTextBox.Text = tempData.Location;

            if (!string.IsNullOrEmpty(tempData.EventLevel))
            {
                foreach (ComboBoxItem item in EventLevelComboBox.Items)
                {
                    if (item.Content.ToString() == tempData.EventLevel)
                    {
                        EventLevelComboBox.SelectedItem = item;
                        break;
                    }
                }
            }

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
            LoadAllStudents();
        }

        private void ClearTempData()
        {
            tempData = new TempEventData();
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

                    eventTypes = context.EventTypes.ToList();
                    EventTypeComboBox.Items.Clear();
                    foreach (var type in eventTypes)
                    {
                        EventTypeComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = type.type_name,
                            Tag = type.event_type_id
                        });
                    }
                    if (EventTypeComboBox.Items.Count > 0)
                        EventTypeComboBox.SelectedIndex = 0;

                    EventLevelComboBox.Items.Clear();
                    var levels = new[] { "Город", "Область", "Республика", "Международный" };
                    foreach (var level in levels)
                    {
                        EventLevelComboBox.Items.Add(new ComboBoxItem { Content = level });
                    }
                    if (EventLevelComboBox.Items.Count > 0)
                        EventLevelComboBox.SelectedIndex = 0;

                    LoadAllStudents();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных: " + ex.Message, "Ошибка",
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
                Text = student.last_name + " " + student.first_name + " " + student.middle_name + " • " + groupName,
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
                image.Source = new System.Windows.Media.Imaging.BitmapImage(
                    new Uri("pack://application:,,,/Images/iconRemove.png"));
                button.ToolTip = "Удалить из участников";
            }
            else
            {
                button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                image.Source = new System.Windows.Media.Imaging.BitmapImage(
                    new Uri("pack://application:,,,/Images/addIcon.png"));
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
                    }
                    UpdateStudentItem(student, false);
                }
                else
                {
                    selectedStudentForResult = student;
                    StudentResultTextBox.IsEnabled = true;
                    StudentResultTextBox.Text = "";
                    AddResultButton.IsEnabled = true;
                    UpdateAllStudentItemsSelection();
                }

                e.Handled = true;
                SaveTempData();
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
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(
                                        new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(
                                        new Uri("pack://application:,,,/Images/addIcon.png"));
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
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(
                                        new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(
                                        new Uri("pack://application:,,,/Images/addIcon.png"));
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
            if (selectedStudentForResult == null || string.IsNullOrWhiteSpace(StudentResultTextBox.Text))
            {
                CustomMessageBox.Show("Выберите студента и введите результат", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            var existingParticipation = studentParticipations.FirstOrDefault(sp => sp.student_id == selectedStudentForResult.student_id);

            if (existingParticipation != null)
            {
                existingParticipation.result = StudentResultTextBox.Text;
                UpdateParticipantCard(existingParticipation);
            }
            else
            {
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
            SaveTempData();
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
                Source = new System.Windows.Media.Imaging.BitmapImage(
                    new Uri("pack://application:,,,/Images/iconRemove.png")),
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
            foreach (var child in ParticipantResultsPanel.Children)
            {
                if (child is Border border && border.Tag is int studentId && studentId == participation.student_id)
                {
                    if (border.Child is Grid grid && grid.Children[0] is StackPanel stackPanel && stackPanel.Children.Count > 0)
                    {
                        var resultTextBlock = stackPanel.Children[0] as TextBlock;
                        if (resultTextBlock != null)
                            resultTextBlock.Text = participation.result;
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
            var button = sender as Button;
            if (button != null && button.Tag is int studentId)
            {
                var participation = studentParticipations.FirstOrDefault(sp => sp.student_id == studentId);
                if (participation != null)
                    studentParticipations.Remove(participation);

                RemoveParticipantCard(studentId);

                var student = allStudents.FirstOrDefault(s => s.student_id == studentId);
                if (student != null)
                    UpdateStudentItem(student, false);

                if (selectedStudentForResult != null && selectedStudentForResult.student_id == studentId)
                {
                    selectedStudentForResult = null;
                    StudentResultTextBox.Text = "";
                    StudentResultTextBox.IsEnabled = false;
                    AddResultButton.IsEnabled = false;
                }
                SaveTempData();
            }
        }

        private void LoadEventData(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    currentEvent = context.Events.FirstOrDefault(o => o.event_id == eventId);
                    if (currentEvent != null)
                    {
                        EventDateTextBox.Text = currentEvent.event_date.ToString("dd.MM.yyyy");
                        EventNameTextBox.Text = currentEvent.event_name;

                        var levelIndex = GetLevelIndex(currentEvent.event_level);
                        if (levelIndex >= 0)
                            EventLevelComboBox.SelectedIndex = levelIndex;

                        var typeIndex = GetEventTypeIndex(currentEvent.event_type_id);
                        if (typeIndex >= 0)
                            EventTypeComboBox.SelectedIndex = typeIndex;

                        EventNominationsTextBox.Text = currentEvent.nominations;
                        EventLocationTextBox.Text = currentEvent.event_location;
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных мероприятия: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadSelectedStudentsForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var participants = context.StudentEvents
                        .Include("Student")
                        .Where(se => se.event_id == eventId)
                        .ToList();

                    studentParticipations.Clear();
                    ParticipantResultsPanel.Children.Clear();

                    foreach (var participation in participants)
                    {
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

        private int GetLevelIndex(string level)
        {
            var levels = new[] { "Город", "Область", "Республика", "Международный" };
            return Array.IndexOf(levels, level);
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

        private void SetDefaultValues()
        {
            EventDateTextBox.Text = DateTime.Now.ToString("dd.MM.yyyy");
            EventNameTextBox.Text = "";
            if (EventLevelComboBox.Items.Count > 0)
                EventLevelComboBox.SelectedIndex = 0;
            if (EventTypeComboBox.Items.Count > 0)
                EventTypeComboBox.SelectedIndex = 0;
            EventNominationsTextBox.Text = "";
            EventLocationTextBox.Text = "";
            studentParticipations.Clear();
            ParticipantResultsPanel.Children.Clear();
            StudentResultTextBox.Text = "";
            StudentResultTextBox.IsEnabled = false;
            AddResultButton.IsEnabled = false;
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
            }
        }

        private void StudentSearchTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (StudentSearchTextBox.Text == "Поиск...")
            {
                StudentSearchTextBox.Text = "";
                StudentSearchTextBox.Foreground = Brushes.White;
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
                mainWindow.LoadPage("Olympiads");
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(EventNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите название мероприятия", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                EventNameTextBox.Focus();
                return;
            }
            if (string.IsNullOrWhiteSpace(EventDateTextBox.Text))
            {
                CustomMessageBox.Show("Выберите дату мероприятия", "Ошибка",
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
                        isEditMode ? "Изменения сохранены" : "Новое мероприятие добавлено",
                        isEditMode ? "Сохранение" : "Добавление",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }

                ResetStudentSearch();

                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                    mainWindow.LoadPage("Olympiads");
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private int SaveEditedEvent(GenioStudentsEntities context)
        {
            if (DateTime.TryParse(EventDateTextBox.Text, out DateTime newDate))
            {
                currentEvent.event_date = newDate;
            }
            currentEvent.event_name = EventNameTextBox.Text.Trim();

            var levelItem = EventLevelComboBox.SelectedItem as ComboBoxItem;
            if (levelItem != null && !string.IsNullOrWhiteSpace(levelItem.Content.ToString()))
                currentEvent.event_level = levelItem.Content.ToString().Trim();

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            if (typeItem != null && typeItem.Tag != null)
                currentEvent.event_type_id = (int)typeItem.Tag;

            currentEvent.nominations = (EventNominationsTextBox.Text ?? "").Trim();
            currentEvent.event_location = (EventLocationTextBox.Text ?? "").Trim();
            currentEvent.is_group_event = false;

            context.Entry(currentEvent).State = EntityState.Modified;
            context.SaveChanges();

            var oldParticipations = context.StudentEvents.Where(se => se.event_id == currentEvent.event_id).ToList();
            context.StudentEvents.RemoveRange(oldParticipations);
            context.SaveChanges();

            if (studentParticipations.Any())
            {
                foreach (var participation in studentParticipations)
                {
                    var newParticipation = new StudentEvent
                    {
                        student_id = participation.student_id,
                        event_id = currentEvent.event_id,
                        result = participation.result
                    };
                    context.StudentEvents.Add(newParticipation);
                }
                context.SaveChanges();
            }
            return currentEvent.event_id;
        }

        private int SaveNewEvent(GenioStudentsEntities context)
        {
            var newEvent = new Event();
            UpdateEventData(newEvent);
            newEvent.is_group_event = false;

            context.Events.Add(newEvent);
            context.SaveChanges();

            int eventId = newEvent.event_id;

            if (studentParticipations.Any())
            {
                foreach (var participation in studentParticipations)
                {
                    var newParticipation = new StudentEvent
                    {
                        student_id = participation.student_id,
                        event_id = eventId,
                        result = participation.result
                    };
                    context.StudentEvents.Add(newParticipation);
                }
                context.SaveChanges();
            }
            return eventId;
        }

        private void UpdateEventData(Event eventItem)
        {
            if (DateTime.TryParse(EventDateTextBox.Text, out DateTime date))
                eventItem.event_date = date;
            else
            {
                eventItem.event_date = DateTime.Now;
                EventDateTextBox.Text = eventItem.event_date.ToString("dd.MM.yyyy");
            }

            eventItem.event_name = EventNameTextBox.Text.Trim();

            var levelItem = EventLevelComboBox.SelectedItem as ComboBoxItem;
            if (levelItem != null && !string.IsNullOrWhiteSpace(levelItem.Content.ToString()))
                eventItem.event_level = levelItem.Content.ToString().Trim();
            else
                eventItem.event_level = "Город";

            var typeItem = EventTypeComboBox.SelectedItem as ComboBoxItem;
            if (typeItem != null && typeItem.Tag != null)
                eventItem.event_type_id = (int)typeItem.Tag;
            else
                eventItem.event_type_id = eventTypes.FirstOrDefault()?.event_type_id ?? 1;

            eventItem.nominations = (EventNominationsTextBox.Text ?? "").Trim();
            eventItem.event_location = (EventLocationTextBox.Text ?? "").Trim();
        }

        private void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            if (isEditMode && eventId > 0)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить это мероприятие?",
                    "Подтверждение удаления",
                    CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            var eventToDelete = context.Events.Find(eventId);
                            if (eventToDelete != null)
                            {
                                context.Events.Remove(eventToDelete);
                                context.SaveChanges();
                            }
                            CustomMessageBox.Show("Мероприятие удалено", "Удаление",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                            ClearTempData();
                            var mainWindow = Window.GetWindow(this) as MainWindow;
                            if (mainWindow != null)
                                mainWindow.LoadPage("Olympiads");
                        }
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
                var page = new AddEditStudPage(false, "AddEditOlimp");
                mainWindow.MainFrame.Navigate(page);
                mainWindow.LockMenu(true);
            }
        }
    }
}