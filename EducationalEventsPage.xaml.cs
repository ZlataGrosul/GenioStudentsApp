using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Data.Entity;

namespace GenioStudentsApp
{
    public partial class EducationalEventsPage : Page
    {
        private bool isEventsSortedAscending = true;
        private bool filtersVisible = false;
        private bool eventInfoVisible = false;
        private TextBox currentDateTextBox = null;
        private DateTime filterStartDate = DateTime.Now.AddYears(-3);
        private DateTime filterEndDate = DateTime.Now.AddYears(1);
        private int selectedEventId = 0;
        private Event selectedEvent = null;
        private List<Event> allEvents = new List<Event>();
        private List<Event> filteredEvents = new List<Event>();
        private List<StudentEvent> eventParticipants = new List<StudentEvent>();
        private string currentSearchText = "";
        private int currentResponsibleFilter = 0;
        private List<Employee> allEmployees = new List<Employee>();
        private Dictionary<int, List<int>> eventResponsibles = new Dictionary<int, List<int>>();

        public EducationalEventsPage()
        {
            InitializeComponent();
            Loaded += EducationalEventsPage_Loaded;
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
                if (filteredEvents.Any())
                {
                    UpdateEventsList();
                }
                if (selectedEventId > 0 && eventParticipants.Any())
                {
                    LoadParticipantsForEvent(selectedEventId);
                }
            });
        }

        private void EducationalEventsPage_Loaded(object sender, RoutedEventArgs e)
        {
            EducationalEventsModeBtn.IsChecked = true;
            ModeSelector.Margin = new Thickness(121, 0, 0, 0);
            UpdateFilterDateTexts();
            LoadAllEducationalEventsFromDatabase();
            LoadEmployeesToComboBox();
            LoadEventResponsibles();
            SearchTextBox.TextChanged += SearchTextBox_TextChanged;
            ApplyAllFilters();
        }

        private void LoadAllEducationalEventsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Events_GetEducationalEvents();
                    allEvents = result.Select(r => new Event
                    {
                        event_id = r.event_id,
                        event_name = r.event_name,
                        event_date = r.event_date,
                        event_type_id = r.event_type_id,
                        event_level = r.event_level,
                        event_location = r.event_location,
                        nominations = r.nominations,
                        is_group_event = r.is_group_event,
                        EventType = new EventType { type_name = r.type_name }
                    }).OrderByDescending(o => o.event_date).ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки воспитательных работ: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEmployeesToComboBox()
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

                    ResponsibleComboBox.Items.Clear();
                    ResponsibleComboBox.Items.Add(new ComboBoxItem { Content = "Все ответственные", Tag = 0 });

                    foreach (var employee in allEmployees)
                    {
                        string fullName = employee.last_name + " " + employee.first_name;
                        if (!string.IsNullOrEmpty(employee.middle_name))
                            fullName += " " + employee.middle_name;

                        ResponsibleComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = fullName,
                            Tag = employee.employee_id
                        });
                    }
                    ResponsibleComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки сотрудников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEventResponsibles()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var assignments = context.EmployeeEvents.ToList();
                    eventResponsibles.Clear();

                    foreach (var assignment in assignments)
                    {
                        if (!eventResponsibles.ContainsKey(assignment.event_id))
                            eventResponsibles[assignment.event_id] = new List<int>();
                        eventResponsibles[assignment.event_id].Add(assignment.employee_id);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки ответственных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ApplyAllFilters()
        {
            try
            {
                filteredEvents = new List<Event>(allEvents);

                if (!string.IsNullOrWhiteSpace(currentSearchText) && currentSearchText != "Поиск...")
                {
                    filteredEvents = filteredEvents
                        .Where(o => o.event_name.ToLower().Contains(currentSearchText.ToLower()) ||
                            (o.event_location != null && o.event_location.ToLower().Contains(currentSearchText.ToLower())) ||
                            (o.nominations != null && o.nominations.ToLower().Contains(currentSearchText.ToLower())))
                        .ToList();
                }

                if (currentResponsibleFilter > 0)
                {
                    filteredEvents = filteredEvents
                        .Where(e => eventResponsibles.ContainsKey(e.event_id) && eventResponsibles[e.event_id].Contains(currentResponsibleFilter))
                        .ToList();
                }

                filteredEvents = filteredEvents
                    .Where(o => o.event_date.Date >= filterStartDate.Date &&
                        o.event_date.Date <= filterEndDate.Date)
                    .ToList();

                filteredEvents = filteredEvents
                    .OrderByDescending(o => o.event_date)
                    .ToList();

                UpdateEventsList();

                if (filteredEvents.Count > 0)
                {
                    if (selectedEventId > 0 && filteredEvents.Any(o => o.event_id == selectedEventId))
                    {
                        SelectEvent(selectedEventId);
                    }
                    else
                    {
                        SelectEvent(filteredEvents[0].event_id);
                    }
                }
                else
                {
                    StudentsList.Children.Clear();
                    selectedEvent = null;
                    selectedEventId = 0;
                    if (allEvents.Count > 0)
                    {
                        EventsList.Children.Clear();
                        var messageText = new TextBlock
                        {
                            Text = "Нет воспитательных работ, соответствующих выбранным фильтрам",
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
                CustomMessageBox.Show("Ошибка применения фильтров: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }


        // Сортировка воспитательных работ по алфавиту
        private void SortEventsButton_Click(object sender, RoutedEventArgs e)
        {
            isEventsSortedAscending = !isEventsSortedAscending;

            if (isEventsSortedAscending)
            {
                SortEventsImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/sortUpIcon.png"));
                filteredEvents = filteredEvents.OrderBy(ev => ev.event_name).ToList();
            }
            else
            {
                SortEventsImage.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/sortDownIcon.png"));
                filteredEvents = filteredEvents.OrderByDescending(ev => ev.event_name).ToList();
            }

            UpdateEventsList();

            if (filteredEvents.Count > 0)
            {
                SelectEvent(filteredEvents[0].event_id);
            }
        }
        private void UpdateEventsList()
        {
            EventsList.Children.Clear();
            foreach (var eventItem in filteredEvents)
            {
                CreateEventCard(eventItem);
            }
        }

        private void CreateEventCard(Event eventItem)
        {
            var border = new Border();
            if (eventItem.event_id == selectedEventId)
            {
                border.Style = (Style)FindResource("SelectedEventCardStyle");
            }
            else
            {
                border.Style = (Style)FindResource("EventCardStyle");
            }
            border.Tag = eventItem.event_id;
            border.MouseLeftButtonDown += EventItem_MouseLeftButtonDown;

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var nameTextBlock = new TextBlock
            {
                Text = eventItem.event_name,
                Style = (Style)FindResource("CardTextStyle"),
                TextTrimming = TextTrimming.CharacterEllipsis
            };

            var dateTextBlock = new TextBlock
            {
                Text = eventItem.event_date.ToString("dd.MM.yyyy"),
                Style = (Style)FindResource("EventDateTextBlockStyle")
            };

            var infoButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 25,
                Height = 25,
                Tag = eventItem.event_id,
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
            infoButton.Click += InfoButton_Click;

            Grid.SetColumn(nameTextBlock, 0);
            Grid.SetColumn(dateTextBlock, 1);
            Grid.SetColumn(infoButton, 2);
            grid.Children.Add(nameTextBlock);
            grid.Children.Add(dateTextBlock);
            grid.Children.Add(infoButton);
            border.Child = grid;
            EventsList.Children.Add(border);
        }

        private void InfoButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag != null)
            {
                int eventId = (int)button.Tag;

                // Снимаем выделение со всех элементов
                foreach (Border border in EventsList.Children)
                {
                    border.Style = (Style)FindResource("EventCardStyle");
                }

                // Находим и выделяем выбранный элемент
                foreach (Border border in EventsList.Children)
                {
                    if (border.Tag != null && border.Tag.ToString() == eventId.ToString())
                    {
                        border.Style = (Style)FindResource("SelectedEventCardStyle");
                        break;
                    }
                }

                selectedEventId = eventId;
                LoadSelectedEventInfo(eventId);
                if (selectedEvent != null)
                {
                    ShowEventInfo();
                }
            }
        }

        private void LoadParticipantsForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // ИСПРАВЛЕНО: используем процедуру usp_StudentEvents_GetParticipantsForEvent
                    var result = context.usp_StudentEvents_GetParticipantsForEvent(eventId);

                    eventParticipants = result.Select(p => new StudentEvent
                    {
                        participation_id = p.participation_id,
                        student_id = p.student_id,
                        event_id = p.event_id,
                        result = p.result,
                        Student = new Student
                        {
                            student_id = p.student_id,
                            last_name = p.last_name,
                            first_name = p.first_name,
                            middle_name = p.middle_name,
                            group_id = p.group_id,
                            Group = new Group { group_name = p.group_name }
                        }
                    }).ToList();

                    StudentsList.Children.Clear();
                    foreach (var participant in eventParticipants)
                    {
                        CreateParticipantCard(participant);
                    }

                    if (eventParticipants.Count == 0)
                    {
                        var messageText = new TextBlock
                        {
                            Text = "Нет участников в этой воспитательной работе",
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
                CustomMessageBox.Show("Ошибка загрузки участников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void CreateParticipantCard(StudentEvent participant)
        {
            var border = new Border();
            border.Style = (Style)FindResource("StudentCardColoredStyle");

            var cardBrushes = new[]
            {
                (SolidColorBrush)FindResource("StudentCardBrush1"),
                (SolidColorBrush)FindResource("StudentCardBrush2"),
                (SolidColorBrush)FindResource("StudentCardBrush3"),
                (SolidColorBrush)FindResource("StudentCardBrush4"),
                (SolidColorBrush)FindResource("StudentCardBrush5")
            };

            var random = new Random(participant.student_id);
            var brushIndex = random.Next(cardBrushes.Length);
            border.Background = cardBrushes[brushIndex];

            string groupName = GetGroupName(participant.Student);
            string resultText = !string.IsNullOrEmpty(participant.result) ? " - " + participant.result : "";

            var textBlock = new TextBlock
            {
                Text = participant.Student.last_name + " " + participant.Student.first_name + " " + participant.Student.middle_name + " - " + groupName + resultText,
                Foreground = Brushes.White,
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 0, 0),
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            border.Child = textBlock;
            StudentsList.Children.Add(border);
        }

        private string GetGroupName(Student student)
        {
            if (student == null) return "Не указана";
            if (student.Group != null && !string.IsNullOrWhiteSpace(student.Group.group_name))
                return student.Group.group_name;
            return "Не указана";
        }

        private void UpdateFilterDateTexts()
        {
            FilterDateFromText.Text = filterStartDate.ToString("dd.MM.yyyy");
            FilterDateToText.Text = filterEndDate.ToString("dd.MM.yyyy");
        }

        private void SelectEvent(int eventId)
        {
            ResetEventSelection();
            foreach (Border border in EventsList.Children)
            {
                if (border.Tag != null && border.Tag.ToString() == eventId.ToString())
                {
                    border.Style = (Style)FindResource("SelectedEventCardStyle");
                    LoadSelectedEventInfo(eventId);
                    LoadParticipantsForEvent(eventId);
                    break;
                }
            }
            selectedEventId = eventId;
            if (eventInfoVisible && selectedEvent != null)
            {
                LoadEventInfoToForm(selectedEvent);
            }
        }

        private void ResetEventSelection()
        {
            foreach (Border border in EventsList.Children)
            {
                border.Style = (Style)FindResource("EventCardStyle");
            }
        }
        private void LoadSelectedEventInfo(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Events_GetById(eventId).FirstOrDefault();
                    if (result != null)
                    {
                        selectedEvent = new Event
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
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки информации о воспитательной работе: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void ShowEventInfo()
        {
            if (selectedEvent == null)
            {
                CustomMessageBox.Show("Выберите воспитательную работу", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }
            EducationalEventsModeBtn.IsChecked = true;
            RightSectionTitle.Text = "О воспитательной работе";
            StudentsSection.Visibility = Visibility.Collapsed;
            EventInfoSection.Visibility = Visibility.Visible;
            eventInfoVisible = true;
            LoadEventInfoToForm(selectedEvent);
        }

        /// <summary>
        /// Заполнение формы информацией о воспитательной работе
        /// </summary>
        private void LoadEventInfoToForm(Event eventItem)
        {
            // Используем динамические ресурсы для цветов
            var textColor = (SolidColorBrush)FindResource("LightTextColor");
            var labelColor = (SolidColorBrush)FindResource("IconGrayColor");
            var accentColor = (SolidColorBrush)FindResource("AccentColor");

            EventDateValue.Text = eventItem.event_date.ToString("dd.MM.yyyy");
            EventDateValue.Foreground = textColor;

            EventNameValue.Text = eventItem.event_name;
            EventNameValue.Foreground = textColor;


            EventTypeValue.Text = eventItem.EventType?.type_name ?? "Не указано";
            EventTypeValue.Foreground = textColor;

            EventNominationsValue.Text = eventItem.nominations;
            EventNominationsValue.Foreground = textColor;

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var results = context.StudentEvents
                        .Where(se => se.event_id == eventItem.event_id)
                        .Select(se => se.result)
                        .Distinct()
                        .ToList();

                    if (results.Any())
                    {
                        EventResultValue.Text = string.Join(", ", results.Where(r => !string.IsNullOrEmpty(r)));
                        EventResultValue.Foreground = textColor;
                    }
                    else
                    {
                        EventResultValue.Text = "Нет данных о результатах";
                        EventResultValue.Foreground = labelColor;
                    }
                }
            }
            catch (Exception ex)
            {
                EventResultValue.Text = "Ошибка загрузки результатов: " + ex.Message;
                EventResultValue.Foreground = accentColor;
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

        private void FiltersBtn_Click(object sender, RoutedEventArgs e)
        {
            filtersVisible = !filtersVisible;
            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Visible;
                FiltersPanel.Margin = new Thickness(10, 0, 20, 15);
                StudentsSection.Margin = new Thickness(10, 0, 20, 225);
                StudentsSection.Height = 280;
                StudentsSection.VerticalAlignment = VerticalAlignment.Top;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonActiveStyle");
                if (eventInfoVisible)
                {
                    eventInfoVisible = false;
                    EventInfoSection.Visibility = Visibility.Collapsed;
                    StudentsSection.Visibility = Visibility.Visible;
                }
            }
            else
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                StudentsSection.Margin = new Thickness(10, 0, 20, 15);
                StudentsSection.Height = Double.NaN;
                StudentsSection.VerticalAlignment = VerticalAlignment.Stretch;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }
        }

        private void ViewMode_Checked(object sender, RoutedEventArgs e)
        {
            var button = sender as RadioButton;
            if (button != null)
            {
                if (button.Name == "GroupsModeBtn")
                {
                    ModeSelector.Margin = new Thickness(2, 0, 0, 0);
                }
                else if (button.Name == "EducationalEventsModeBtn")
                {
                    ModeSelector.Margin = new Thickness(121, 0, 0, 0);
                }

                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    if (button.Name == "GroupsModeBtn")
                    {
                        mainWindow.LoadPage("GroupEvents");
                    }
                    else if (button.Name == "EducationalEventsModeBtn")
                    {
                        mainWindow.LoadPage("EducationalEvents");
                    }
                }
            }
        }

        private void ReportBtn_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow?.MainFrame != null)
            {
                mainWindow.MainFrame.Navigate(new ReportsPage("Olympiad"));
                mainWindow.UpdateActiveMenuButton("Reports");
            }
        }

        private void EventItem_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border != null && border.Tag != null)
            {
                int.TryParse(border.Tag.ToString(), out int eventId);
                if (e.ClickCount == 2)
                {
                    selectedEventId = eventId;
                    LoadSelectedEventInfo(eventId);
                    ShowEventInfo();
                }
                else
                {
                    SelectEvent(eventId);
                }
            }
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            RightSectionTitle.Text = "Учащиеся";
            EventInfoSection.Visibility = Visibility.Collapsed;
            StudentsSection.Visibility = Visibility.Visible;
            eventInfoVisible = false;
        }

        private void AddButton_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                mainWindow.LoadPage("AddEditEducationalEvent");
            }
        }

        private void EditButton_Click(object sender, RoutedEventArgs e)
        {
            if (selectedEventId > 0)
            {
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    var page = new AddEditEducationalEventPage(selectedEventId);
                    mainWindow.MainFrame.Navigate(page);
                    mainWindow.LockMenu(true);
                }
            }
            else
            {
                CustomMessageBox.Show("Выберите воспитательную работу для редактирования", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
            }
        }

        private void FilterDateFromButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = FilterDateFromText;
            ShowDatePicker(filterStartDate);
        }

        private void FilterDateToButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = FilterDateToText;
            ShowDatePicker(filterEndDate);
        }

        private void ShowDatePicker(DateTime initialDate)
        {
            DatePickerCalendar.SelectedDate = initialDate;
            DatePickerCalendar.DisplayDate = initialDate;
            if (currentDateTextBox == FilterDateFromText)
            {
                DatePickerPopup.PlacementTarget = FilterDateFromButton;
            }
            else
            {
                DatePickerPopup.PlacementTarget = FilterDateToButton;
            }
            DatePickerPopup.IsOpen = true;
        }

        private void DatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DatePickerCalendar.SelectedDate.HasValue && currentDateTextBox != null)
            {
                var selectedDate = DatePickerCalendar.SelectedDate.Value;
                // Проверки дата "с" не может быть позже даты "по", дата "по" не может быть раньше даты "с"
                if (currentDateTextBox.Name == "FilterDateFromText" && selectedDate > filterEndDate)
                {
                    CustomMessageBox.Show("Дата начала периода не может быть позже даты окончания!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    return;
                }

                if (currentDateTextBox.Name == "FilterDateToText" && selectedDate < filterStartDate)
                {
                    CustomMessageBox.Show("Дата окончания периода не может быть раньше даты начала!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    return;
                }

                if (currentDateTextBox.Name == "FilterDateFromText")
                {
                    filterStartDate = selectedDate;
                }
                else if (currentDateTextBox.Name == "FilterDateToText")
                {
                    filterEndDate = selectedDate;
                }
                currentDateTextBox.Text = selectedDate.ToString("dd.MM.yyyy");
                DatePickerPopup.IsOpen = false;
                ApplyAllFilters();
            }
        }

        private void ResponsibleComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var selectedItem = ResponsibleComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null && selectedItem.Tag != null)
            {
                currentResponsibleFilter = (int)selectedItem.Tag;
                ApplyAllFilters();
            }
        }

        private void ResetFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            currentSearchText = "";
            currentResponsibleFilter = 0;
            filterStartDate = DateTime.Now.AddYears(-3);
            filterEndDate = DateTime.Now.AddYears(1);
            SearchTextBox.Text = "Поиск...";
            SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
            ResponsibleComboBox.SelectedIndex = 0;
            UpdateFilterDateTexts();
            ApplyAllFilters();
        }
    }
}