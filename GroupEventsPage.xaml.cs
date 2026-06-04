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
    /// <summary>
    /// Страница для отображения и управления групповыми мероприятиями и группами-участниками
    /// </summary>
    public partial class GroupEventsPage : Page
    {
        private bool isEventsSortedAscending = true;
        private bool filtersVisible = false;
        private bool groupInfoVisible = false;
        private bool eventInfoVisible = false;
        private int selectedEventId = 0;
        private int selectedGroupId = 0;
        private Event selectedEvent = null;
        private Group selectedGroup = null;
        private List<Event> allGroupEvents = new List<Event>();
        private List<Event> filteredEvents = new List<Event>();
        private List<Group> allGroups = new List<Group>();
        private List<GroupEvent> eventParticipants = new List<GroupEvent>();
        private string currentSearchText = "";
        private Dictionary<int, string> specializationsDict = new Dictionary<int, string>();
        private Dictionary<int, string> curatorsDict = new Dictionary<int, string>();
        private TextBox currentDateTextBox = null;
        private DateTime filterStartDate = DateTime.Now.AddYears(-3);
        private DateTime filterEndDate = DateTime.Now.AddYears(1);
        private int currentCuratorFilter = 0;
        private List<Employee> allCurators = new List<Employee>();
        private Dictionary<int, List<int>> eventCurators = new Dictionary<int, List<int>>();

        public GroupEventsPage()
        {
            InitializeComponent();
            Loaded += GroupEventsPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
            this.Loaded += (s, e) =>
            {
                // Регистрация горячих клавиш
                CommandBinding addBindingCmd = new CommandBinding(ApplicationCommands.New, (s2, e2) => AddGroupEventButton_Click(null, null));
                CommandBinding editBindingCmd = new CommandBinding(ApplicationCommands.Open, (s2, e2) => EditGroupEventButton_Click(null, null));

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
                    LoadGroupsForEvent(selectedEventId);
                }
                if (selectedEvent != null && eventInfoVisible)
                {
                    LoadEventInfoToForm(selectedEvent);
                }
                if (selectedGroup != null && groupInfoVisible)
                {
                    LoadGroupInfoToForm(selectedGroup);
                }
            });
        }

        private void GroupEventsPage_Loaded(object sender, RoutedEventArgs e)
        {
            GroupsModeBtn.IsChecked = true;
            ModeSelector.Margin = new Thickness(2, 0, 0, 0);
            LoadSpecializationsFromDatabase();
            LoadAllGroupsFromDatabase();
            LoadAllGroupEventsFromDatabase();
            LoadCuratorsToComboBox();
            LoadEventCurators();
            UpdateFilterDateTexts();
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
                    specializationsDict = result.ToDictionary(r => r.specialization_id, r => r.spec_name);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadAllGroupsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Groups_GetAll(false);
                    allGroups = result.Select(r => new Group
                    {
                        group_id = r.group_id,
                        group_name = r.group_name,
                        specialization_id = r.specialization_id,
                        curator_id = r.curator_id,
                        is_active = r.is_active,
                        start_year = r.start_year,
                        end_year = r.end_year
                    }).OrderBy(g => g.group_name).ToList();

                    var employeesResult = context.usp_Employees_GetAll();
                    curatorsDict = employeesResult.ToDictionary(e => e.employee_id,
                        e => e.last_name + " " + e.first_name + " " + e.middle_name);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadAllGroupEventsFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Events_GetAllGroupEvents();
                    allGroupEvents = result.Select(r => new Event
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
                    }).OrderByDescending(e => e.event_date).ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групповых мероприятий: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadCuratorsToComboBox()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var employeesResult = context.usp_Employees_GetAll().ToList();
                    allCurators = employeesResult.Select(e => new Employee
                    {
                        employee_id = e.employee_id,
                        last_name = e.last_name,
                        first_name = e.first_name,
                        middle_name = e.middle_name,
                        phone = e.phone
                    }).ToList();

                    CuratorComboBox.Items.Clear();
                    CuratorComboBox.Items.Add(new ComboBoxItem { Content = "Все кураторы", Tag = 0 });

                    foreach (var curator in allCurators)
                    {
                        string fullName = curator.last_name + " " + curator.first_name;
                        if (!string.IsNullOrEmpty(curator.middle_name))
                            fullName += " " + curator.middle_name;

                        CuratorComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = fullName,
                            Tag = curator.employee_id
                        });
                    }
                    CuratorComboBox.SelectedIndex = 0;
                    CuratorComboBox.SelectionChanged += CuratorComboBox_SelectionChanged;
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки кураторов: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEventCurators()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_GroupEvents_GetEventCurators();

                    eventCurators.Clear();
                    foreach (var item in result)
                    {
                        if (item.curator_id.HasValue)
                        {
                            if (!eventCurators.ContainsKey(item.event_id))
                                eventCurators[item.event_id] = new List<int>();

                            if (!eventCurators[item.event_id].Contains(item.curator_id.Value))
                                eventCurators[item.event_id].Add(item.curator_id.Value);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Ошибка загрузки кураторов мероприятий: " + ex.Message);
            }
        }
        private void UpdateFilterDateTexts()
        {
            FilterDateFromText.Text = filterStartDate.ToString("dd.MM.yyyy");
            FilterDateToText.Text = filterEndDate.ToString("dd.MM.yyyy");
        }

        private bool DoesEventHaveMatchingGroup(int eventId, HashSet<int> matchingGroupIds)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    return context.GroupEvents
                        .Any(ge => ge.event_id == eventId && matchingGroupIds.Contains(ge.group_id));
                }
            }
            catch
            {
                return false;
            }
        }

        private void ApplyAllFilters()
        {
            try
            {
                filteredEvents = new List<Event>(allGroupEvents);

                // Поиск по названию мероприятия, месту, номинациям и группам-участникам
                if (!string.IsNullOrWhiteSpace(currentSearchText) && currentSearchText != "Поиск...")
                {
                    string searchLower = currentSearchText.ToLower();

                    // Получаем ID групп, которые соответствуют поиску
                    var matchingGroupIds = allGroups
                        .Where(g => g.group_name.ToLower().Contains(searchLower) ||
                                    (specializationsDict.ContainsKey(g.specialization_id) &&
                                     specializationsDict[g.specialization_id].ToLower().Contains(searchLower)))
                        .Select(g => g.group_id)
                        .ToHashSet();

                    filteredEvents = filteredEvents
                        .Where(e => e.event_name.ToLower().Contains(searchLower) ||
                                    (e.event_location != null && e.event_location.ToLower().Contains(searchLower)) ||
                                    (e.nominations != null && e.nominations.ToLower().Contains(searchLower)) ||
                                    DoesEventHaveMatchingGroup(e.event_id, matchingGroupIds))
                        .ToList();
                }

                // Фильтр по куратору
                if (currentCuratorFilter > 0)
                {
                    filteredEvents = filteredEvents
                        .Where(e => eventCurators.ContainsKey(e.event_id) && eventCurators[e.event_id].Contains(currentCuratorFilter))
                        .ToList();
                }

                // Фильтр по диапазону дат
                filteredEvents = filteredEvents
                    .Where(e => e.event_date.Date >= filterStartDate.Date && e.event_date.Date <= filterEndDate.Date)
                    .ToList();

                filteredEvents = filteredEvents.OrderByDescending(e => e.event_date).ToList();
                UpdateEventsList();

                if (filteredEvents.Count > 0)
                {
                    if (selectedEventId > 0 && filteredEvents.Any(e => e.event_id == selectedEventId))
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
                    GroupsList.Children.Clear();
                    selectedEvent = null;
                    selectedEventId = 0;

                    EventsList.Children.Clear();
                    var messageText = new TextBlock
                    {
                        Text = "Нет мероприятий, соответствующих выбранным фильтрам",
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
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка применения фильтров: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        // Сортировка групповых мероприятий по алфавиту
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

        private void LoadGroupsForEvent(int eventId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_GroupEvents_GetByEventWithGroupDetails(eventId);

                    eventParticipants = result.Select(p => new GroupEvent
                    {
                        participation_id = p.participation_id,
                        group_id = p.group_id,
                        event_id = p.event_id,
                        result = p.result,
                        Group = new Group
                        {
                            group_id = p.group_id,
                            group_name = p.group_name,
                            specialization_id = p.specialization_id,
                            curator_id = p.curator_id
                        }
                    }).ToList();

                    GroupsList.Children.Clear();
                    foreach (var participant in eventParticipants)
                    {
                        CreateGroupParticipantCard(participant);
                    }

                    if (eventParticipants.Count == 0)
                    {
                        var messageText = new TextBlock
                        {
                            Text = "Нет групп-участников в этом мероприятии",
                            Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                            FontSize = 14,
                            HorizontalAlignment = HorizontalAlignment.Center,
                            VerticalAlignment = VerticalAlignment.Center,
                            TextAlignment = TextAlignment.Center,
                            Margin = new Thickness(0, 20, 0, 0)
                        };
                        GroupsList.Children.Add(messageText);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп-участников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void CreateGroupParticipantCard(GroupEvent participant)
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

            var random = new Random(participant.group_id);
            var brushIndex = random.Next(cardBrushes.Length);
            border.Background = cardBrushes[brushIndex];

            string specName = specializationsDict.ContainsKey(participant.Group.specialization_id)
                ? specializationsDict[participant.Group.specialization_id]
                : "Не указана";

            string resultText = !string.IsNullOrEmpty(participant.result) ? " • " + participant.result : "";

            var textBlock = new TextBlock
            {
                Text = participant.Group.group_name + " • " + specName + resultText,
                Foreground = Brushes.White,
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 0, 0),
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            border.Child = textBlock;
            GroupsList.Children.Add(border);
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
                    LoadGroupsForEvent(eventId);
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
                    var result = context.usp_Events_GetByIdWithType(eventId).FirstOrDefault();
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
                CustomMessageBox.Show("Ошибка загрузки информации о мероприятии: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void ShowEventInfo()
        {
            if (selectedEvent == null)
            {
                CustomMessageBox.Show("Выберите мероприятие", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                filtersVisible = false;
                GroupsSection.Margin = new Thickness(10, 0, 20, 15);
                GroupsSection.Height = Double.NaN;
                GroupsSection.VerticalAlignment = VerticalAlignment.Stretch;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }

            if (groupInfoVisible)
            {
                GroupInfoSection.Visibility = Visibility.Collapsed;
                groupInfoVisible = false;
            }

            RightSectionTitle.Text = "О мероприятии";
            GroupsSection.Visibility = Visibility.Collapsed;
            EventInfoSection.Visibility = Visibility.Visible;
            eventInfoVisible = true;
            LoadEventInfoToForm(selectedEvent);
        }

        private void LoadEventInfoToForm(Event eventItem)
        {
            var textColor = (SolidColorBrush)FindResource("LightTextColor");
            var labelColor = (SolidColorBrush)FindResource("IconGrayColor");

            EventDateValue.Text = eventItem.event_date.ToString("dd.MM.yyyy");
            EventDateValue.Foreground = textColor;

            EventNameValue.Text = eventItem.event_name;
            EventNameValue.Foreground = textColor;

            EventLevelValue.Text = eventItem.event_level ?? "Не указан";
            EventLevelValue.Foreground = textColor;

            EventTypeValue.Text = eventItem.EventType?.type_name ?? "Не указан";
            EventTypeValue.Foreground = textColor;

            EventNominationsValue.Text = eventItem.nominations ?? "Не указаны";
            EventNominationsValue.Foreground = textColor;

            EventLocationValue.Text = eventItem.event_location ?? "Не указано";
            EventLocationValue.Foreground = textColor;

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var results = context.GroupEvents
                        .Where(ge => ge.event_id == eventItem.event_id)
                        .Select(ge => ge.result)
                        .Distinct()
                        .ToList();

                    if (results.Any() && results.Any(r => !string.IsNullOrEmpty(r)))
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
                EventResultValue.Foreground = (SolidColorBrush)FindResource("AccentColor");
            }
        }

        private void LoadSelectedGroupInfo(int groupId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Groups_GetById(groupId).FirstOrDefault();
                    if (result != null)
                    {
                        selectedGroup = new Group
                        {
                            group_id = result.group_id,
                            group_name = result.group_name,
                            specialization_id = result.specialization_id,
                            curator_id = result.curator_id
                        };
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки информации о группе: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadGroupInfoToForm(Group group)
        {
            var textColor = (SolidColorBrush)FindResource("LightTextColor");

            GroupNameValue.Text = group.group_name;
            GroupNameValue.Foreground = textColor;

            GroupSpecializationValue.Text = specializationsDict.ContainsKey(group.specialization_id)
                ? specializationsDict[group.specialization_id]
                : "Не указана";
            GroupSpecializationValue.Foreground = textColor;

            GroupCuratorValue.Text = group.curator_id.HasValue && curatorsDict.ContainsKey(group.curator_id.Value)
                ? curatorsDict[group.curator_id.Value]
                : "Не назначен";
            GroupCuratorValue.Foreground = textColor;
        }

        private void ShowGroupInfo()
        {
            if (selectedGroup == null)
            {
                CustomMessageBox.Show("Выберите группу", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (filtersVisible)
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                filtersVisible = false;
                GroupsSection.Margin = new Thickness(10, 0, 20, 15);
                GroupsSection.Height = Double.NaN;
                GroupsSection.VerticalAlignment = VerticalAlignment.Stretch;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonStyle");
            }

            if (eventInfoVisible)
            {
                EventInfoSection.Visibility = Visibility.Collapsed;
                eventInfoVisible = false;
            }

            RightSectionTitle.Text = "О группе";
            GroupsSection.Visibility = Visibility.Collapsed;
            GroupInfoSection.Visibility = Visibility.Visible;
            groupInfoVisible = true;
            LoadGroupInfoToForm(selectedGroup);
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

        private void GroupItem_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border != null && border.Tag != null)
            {
                int.TryParse(border.Tag.ToString(), out int groupId);
                if (e.ClickCount == 2)
                {
                    selectedGroupId = groupId;
                    LoadSelectedGroupInfo(groupId);
                    ShowGroupInfo();
                }
                else
                {
                    selectedGroupId = groupId;
                    LoadSelectedGroupInfo(groupId);
                }
            }
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            RightSectionTitle.Text = "Группы-участники";
            EventInfoSection.Visibility = Visibility.Collapsed;
            GroupInfoSection.Visibility = Visibility.Collapsed;
            GroupsSection.Visibility = Visibility.Visible;
            groupInfoVisible = false;
            eventInfoVisible = false;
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
                GroupsSection.Margin = new Thickness(10, 0, 20, 225);
                GroupsSection.Height = 280;
                GroupsSection.VerticalAlignment = VerticalAlignment.Top;
                FiltersBtn.Style = (Style)FindResource("FiltersButtonActiveStyle");
                if (eventInfoVisible)
                {
                    eventInfoVisible = false;
                    EventInfoSection.Visibility = Visibility.Collapsed;
                    GroupsSection.Visibility = Visibility.Visible;
                }
                if (groupInfoVisible)
                {
                    groupInfoVisible = false;
                    GroupInfoSection.Visibility = Visibility.Collapsed;
                    GroupsSection.Visibility = Visibility.Visible;
                }
                RightSectionTitle.Text = "Группы-участники";
            }
            else
            {
                FiltersPanel.Visibility = Visibility.Collapsed;
                GroupsSection.Margin = new Thickness(10, 0, 20, 15);
                GroupsSection.Height = Double.NaN;
                GroupsSection.VerticalAlignment = VerticalAlignment.Stretch;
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
                    ModeSelector.Margin = new Thickness(128, 0, 0, 0);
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
                ReportsPage.SelectedGroupId = selectedGroupId;
                mainWindow.MainFrame.Navigate(new ReportsPage("Group"));
                mainWindow.UpdateActiveMenuButton("Reports");
            }
        }

        private void AddGroupEventButton_Click(object sender, RoutedEventArgs e)
        {
            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                var page = new AddEditGroupEventPage();
                mainWindow.MainFrame.Navigate(page);
                mainWindow.LockMenu(true);
            }
        }

        private void EditGroupEventButton_Click(object sender, RoutedEventArgs e)
        {
            if (selectedEventId > 0)
            {
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    var page = new AddEditGroupEventPage(selectedEventId);
                    mainWindow.MainFrame.Navigate(page);
                    mainWindow.LockMenu(true);
                }
            }
            else
            {
                CustomMessageBox.Show("Выберите мероприятие для редактирования", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
            }
        }

        private void CuratorComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var selectedItem = CuratorComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null && selectedItem.Tag != null)
            {
                currentCuratorFilter = (int)selectedItem.Tag;
                ApplyAllFilters();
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
                // Проверка дата "с" не может быть позже даты "по", дата "по" не может быть раньше даты "с"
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

        private void ResetFiltersButton_Click(object sender, RoutedEventArgs e)
        {
            currentSearchText = "";
            currentCuratorFilter = 0;
            filterStartDate = DateTime.Now.AddYears(-3);
            filterEndDate = DateTime.Now.AddYears(1);

            SearchTextBox.Text = "Поиск...";
            SearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));

            CuratorComboBox.SelectedIndex = 0;
            UpdateFilterDateTexts();
            ApplyAllFilters();
        }
    }
}