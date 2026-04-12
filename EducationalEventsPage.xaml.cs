using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace GenioStudentsApp
{
    /// <summary>
    /// Страница для отображения и управления воспитательными работами
    /// </summary>
    public partial class EducationalEventsPage : Page
    {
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
        private int currentTypeFilter = 0;
        private List<EventType> eventTypes = new List<EventType>();

        public EducationalEventsPage()
        {
            InitializeComponent();
            Loaded += EducationalEventsPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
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
            ModeSelector.Margin = new Thickness(121, 0, 0, 0); // Выделение на "Восп. работы" (правая кнопка)
            UpdateFilterDateTexts();
            LoadAllEducationalEventsFromDatabase();
            LoadEventTypesToComboBox();
            FiltersComboBox.SelectionChanged += FiltersComboBox_SelectionChanged;
            SearchTextBox.TextChanged += SearchTextBox_TextChanged;
            ApplyAllFilters();
        }

        /// <summary>
        /// Загрузка всех воспитательных работ (фильтрация по типу мероприятия)
        /// </summary>
        private void LoadAllEducationalEventsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var educationalType = context.EventTypes
                        .FirstOrDefault(et => et.type_name.Contains("Воспитательная"));
                    int educationalTypeId = educationalType?.event_type_id ?? 2;

                    // Загружаем только индивидуальные воспитательные работы (is_group_event = false)
                    allEvents = context.Events
                        .Where(e => e.event_type_id == educationalTypeId && e.is_group_event == false)
                        .OrderByDescending(o => o.event_date)
                        .ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки воспитательных работ: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// Применение всех фильтров к списку воспитательных работ
        /// </summary>
        private void ApplyAllFilters()
        {
            try
            {
                filteredEvents = new List<Event>(allEvents);

                // Фильтр по поисковому запросу
                if (!string.IsNullOrWhiteSpace(currentSearchText) && currentSearchText != "Поиск...")
                {
                    filteredEvents = filteredEvents
                        .Where(o => o.event_name.ToLower().Contains(currentSearchText.ToLower()) ||
                            o.event_location.ToLower().Contains(currentSearchText.ToLower()) ||
                            o.nominations.ToLower().Contains(currentSearchText.ToLower()))
                        .ToList();
                }

                // Фильтр по типу мероприятия
                if (currentTypeFilter > 0)
                {
                    filteredEvents = filteredEvents
                        .Where(o => o.event_type_id == currentTypeFilter)
                        .ToList();
                }

                // Фильтр по диапазону дат
                filteredEvents = filteredEvents
                    .Where(o => o.event_date.Date >= filterStartDate.Date &&
                        o.event_date.Date <= filterEndDate.Date)
                    .ToList();

                // Сортировка по дате (новые сверху)
                filteredEvents = filteredEvents
                    .OrderByDescending(o => o.event_date)
                    .ToList();

                UpdateEventsList();

                // Выбор первого мероприятия из отфильтрованного списка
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

        /// <summary>
        /// Обновление списка воспитательных работ в UI
        /// </summary>
        private void UpdateEventsList()
        {
            EventsList.Children.Clear();
            foreach (var eventItem in filteredEvents)
            {
                CreateEventCard(eventItem);
            }
        }

        /// <summary>
        /// Создание карточки воспитательной работы для отображения в списке
        /// </summary>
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
                Foreground = (SolidColorBrush)FindResource("WindowBackground"),
                FontSize = 11,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 0, 10, 0)
            };

            // Кнопка для отображения подробной информации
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

        /// <summary>
        /// Обработчик кнопки информации о воспитательной работе
        /// </summary>
        private void InfoButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag != null)
            {
                int eventId = (int)button.Tag;
                selectedEventId = eventId;
                LoadSelectedEventInfo(eventId);
                if (selectedEvent != null)
                {
                    ShowEventInfo();
                }
            }
        }

        /// <summary>
        /// Загрузка типов воспитательных работ в выпадающий список
        /// </summary>
        private void LoadEventTypesToComboBox()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_EventTypes_GetAll();
                    eventTypes = result.Select(r => new EventType
                    {
                        event_type_id = r.event_type_id,
                        type_name = r.type_name
                    }).ToList();

                    FiltersComboBox.Items.Clear();
                    FiltersComboBox.Items.Add(new ComboBoxItem { Content = "Все воспитательные работы", Tag = 0 });
                    foreach (var type in eventTypes)
                    {
                        FiltersComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = type.type_name,
                            Tag = type.event_type_id
                        });
                    }
                    FiltersComboBox.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки типов воспитательных работ: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// Загрузка участников воспитательной работы
        /// </summary>
        private void LoadParticipantsForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // Прямой запрос к таблицам вместо хранимой процедуры
                    var query = from se in context.StudentEvents
                                join s in context.Students on se.student_id equals s.student_id
                                join g in context.Groups on s.group_id equals g.group_id into gj
                                from g in gj.DefaultIfEmpty()
                                where se.event_id == eventId
                                select new
                                {
                                    se.participation_id,
                                    se.student_id,
                                    se.event_id,
                                    se.result,
                                    s.last_name,
                                    s.first_name,
                                    s.middle_name,
                                    s.group_id,
                                    group_name = g != null ? g.group_name : "Не указана"
                                };

                    var participantsData = query.ToList();

                    eventParticipants = participantsData.Select(p => new StudentEvent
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

        /// <summary>
        /// Создание карточки участника для отображения в списке
        /// </summary>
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

        /// <summary>
        /// Получение названия группы по студенту
        /// </summary>
        private string GetGroupName(Student student)
        {
            if (student == null) return "Не указана";
            if (student.Group != null && !string.IsNullOrWhiteSpace(student.Group.group_name))
                return student.Group.group_name;
            return "Не указана";
        }

        /// <summary>
        /// Обновление текстовых полей дат фильтра
        /// </summary>
        private void UpdateFilterDateTexts()
        {
            FilterDateFromText.Text = filterStartDate.ToString("dd.MM.yyyy");
            FilterDateToText.Text = filterEndDate.ToString("dd.MM.yyyy");
        }

        /// <summary>
        /// Выбор воспитательной работы
        /// </summary>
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

        /// <summary>
        /// Сброс выделения воспитательных работ
        /// </summary>
        private void ResetEventSelection()
        {
            foreach (Border border in EventsList.Children)
            {
                border.Style = (Style)FindResource("EventCardStyle");
            }
        }

        /// <summary>
        /// Загрузка информации о выбранной воспитательной работе
        /// </summary>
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

        /// <summary>
        /// Отображение информации о воспитательной работе в правой панели
        /// </summary>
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
            EventDateValue.Text = eventItem.event_date.ToString("dd.MM.yyyy");
            EventNameValue.Text = eventItem.event_name;
            EventLevelValue.Text = eventItem.event_level;
            EventTypeValue.Text = eventItem.EventType?.type_name ?? "Не указано";
            EventNominationsValue.Text = eventItem.nominations;
            EventLocationValue.Text = eventItem.event_location;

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
                    }
                    else
                    {
                        EventResultValue.Text = "Нет данных о результатах";
                    }
                }
            }
            catch (Exception ex)
            {
                EventResultValue.Text = "Ошибка загрузки результатов: " + ex.Message;
            }
        }

        // Обработчики событий UI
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
                // Обновляем положение выделения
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
                mainWindow.MainFrame.Navigate(new ReportsPage("EducationalEvent"));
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

        private void FiltersComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var selectedItem = FiltersComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null && selectedItem.Tag != null)
            {
                currentTypeFilter = (int)selectedItem.Tag;
                ApplyAllFilters();
            }
        }

        private void ResetFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            currentSearchText = "";
            currentTypeFilter = 0;
            filterStartDate = DateTime.Now.AddYears(-3);
            filterEndDate = DateTime.Now.AddYears(1);
            SearchTextBox.Text = "Поиск...";
            SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
            FiltersComboBox.SelectedIndex = 0;
            UpdateFilterDateTexts();
            ApplyAllFilters();
        }
    }
}