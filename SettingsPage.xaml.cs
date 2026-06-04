using System;
using System.Collections.Generic;
using System.Data.Entity.Core.Objects;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace GenioStudentsApp
{
    public partial class SettingsPage : Page
    {
        private string returnToPage = null;
        private int returnEventId = 0;
        private bool isFromAddEditGroupEventPage = false;

        // Флаг отображения архивных групп
        private bool showArchivedGroups = false;

        // Данные для специальностей
        private List<Specialization> allSpecializations = new List<Specialization>();
        private Specialization currentEditingSpecialization = null;

        // Данные для типов мероприятий
        private List<EventType> allEventTypes = new List<EventType>();
        private EventType currentEditingEventType = null;

        // Данные для групп
        private List<Group> allGroups = new List<Group>();
        private Group currentEditingGroup = null;
        private string currentGroupLetter = "";

        // Данные для сотрудников
        private List<Employee> allEmployeesList = new List<Employee>();
        private Employee currentEditingEmployee = null;
        private bool isPhoneTextChanging = false;

        // Состояния свертывания фреймов
        private bool isSpecialtiesCollapsed = false;
        private bool isEventTypesCollapsed = false;
        private bool isGroupsCollapsed = false;
        private bool isEmployeesCollapsed = false;

        // Переменные для работы с датами группы
        private TextBox currentGroupDateTextBox = null;
        private DateTime groupStartDate;
        private DateTime groupEndDate;

        // Карта соответствия специальностей и букв для группы
        private Dictionary<string, string> specializationLetterMap = new Dictionary<string, string>();

        public SettingsPage()
        {
            InitializeComponent();
            Loaded += SettingsPage_Loaded;
            InitializeSpecializationLetterMap();
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                RefreshSpecialtiesList();
                RefreshEventTypesList();
                RefreshGroupsList();
                RefreshEmployeesList();
            });
        }

        private void InitializeSpecializationLetterMap()
        {
            specializationLetterMap["Правоведение"] = "П";
            specializationLetterMap["Разработка и сопровождение программного обеспечения информационных систем"] = "Т";
            specializationLetterMap["Бухгалтерский учёт анализ и контроль"] = "Б";
            specializationLetterMap["Банковская деятельность"] = "Д";
            specializationLetterMap["Операционная деятельность в логистике"] = "Л";
            specializationLetterMap["Торговая деятельность"] = "К";
            specializationLetterMap["Планово-экономическая и аналитическая деятельность"] = "Э";
        }

        private void SettingsPage_Loaded(object sender, RoutedEventArgs e)
        {
            // Проверяем, есть ли страница для возврата
            if (App.Current.Properties.Contains("ReturnToPage"))
            {
                returnToPage = App.Current.Properties["ReturnToPage"].ToString();

                if (returnToPage == "AddEditGroupEventPage")
                {
                    isFromAddEditGroupEventPage = true;

                    // Показываем кнопку возврата
                    if (ReturnToPreviousPageButton != null)
                    {
                        ReturnToPreviousPageButton.Visibility = Visibility.Visible;
                    }
                }

                if (App.Current.Properties.Contains("ReturnEventId"))
                {
                    returnEventId = (int)App.Current.Properties["ReturnEventId"];
                }
            }
            else
            {
                // Скрываем кнопку возврата, если пришли не из AddEditGroupEventPage
                if (ReturnToPreviousPageButton != null)
                {
                    ReturnToPreviousPageButton.Visibility = Visibility.Collapsed;
                }
                isFromAddEditGroupEventPage = false;
            }

            LoadSpecializationsFromDatabase();
            LoadEventTypesFromDatabase();
            LoadEmployeesFromDatabase();
            LoadGroupsFromDatabase();
            UpdateAllGroupsActivity();
            SetupCollapseButtons();
        }

        // ==================== ФОРМАТИРОВАНИЕ ТЕЛЕФОНА ====================

        private void EmployeePhoneTextBox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            foreach (char c in e.Text)
                if (!char.IsDigit(c) && c != '+' && c != '-' && c != '(' && c != ')' && c != ' ')
                {
                    e.Handled = true;
                    return;
                }
        }

        private void EmployeePhoneTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!isPhoneTextChanging)
            {
                isPhoneTextChanging = true;
                FormatPhoneNumber(EmployeePhoneTextBox);
                isPhoneTextChanging = false;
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

        // Обновляет даты начала и окончания на основе номера группы
        private void UpdateDatesFromGroupNumber()
        {
            if (string.IsNullOrWhiteSpace(GroupNumberTextBox.Text) || GroupNumberTextBox.Text.Length != 3)
                return;

            string groupNumber = GroupNumberTextBox.Text.Trim();

            if (GroupSpecialtyComboBox.SelectedItem is ComboBoxItem selectedItem && selectedItem.Tag != null)
            {
                int specializationId = (int)selectedItem.Tag;

                try
                {
                    var dateInfo = CalculateGroupDates(groupNumber, specializationId, null);
                    groupStartDate = dateInfo.admissionDate;
                    groupEndDate = dateInfo.graduationDate;

                    GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
                    GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("Ошибка расчета дат: " + ex.Message);
                }
            }
        }
        private void GroupNumberTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(GroupNumberTextBox.Text))
                return;

            if (GroupNumberTextBox.Text.Length == 3 && int.TryParse(GroupNumberTextBox.Text, out _))
            {
                UpdateDatesFromGroupNumber();
            }
        }
        private void GroupStartDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentGroupDateTextBox = GroupStartDateText;
            GroupDatePickerCalendar.SelectedDate = groupStartDate;
            GroupDatePickerCalendar.DisplayDate = groupStartDate;
            GroupDatePickerPopup.PlacementTarget = GroupStartDateButton;
            GroupDatePickerPopup.IsOpen = true;
        }

        private void GroupEndDateButton_Click(object sender, RoutedEventArgs e)
        {
            currentGroupDateTextBox = GroupEndDateText;
            GroupDatePickerCalendar.SelectedDate = groupEndDate;
            GroupDatePickerCalendar.DisplayDate = groupEndDate;
            GroupDatePickerPopup.PlacementTarget = GroupEndDateButton;
            GroupDatePickerPopup.IsOpen = true;
        }

        private void GroupDatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (GroupDatePickerCalendar.SelectedDate.HasValue && currentGroupDateTextBox != null)
            {
                var selectedDate = GroupDatePickerCalendar.SelectedDate.Value;

                if (currentGroupDateTextBox == GroupStartDateText)
                {
                    // Проверка: дата начала не может быть позже даты окончания
                    if (selectedDate > groupEndDate)
                    {
                        CustomMessageBox.Show("Дата начала не может быть позже даты окончания обучения!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }
                    groupStartDate = selectedDate;
                    GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
                }
                else if (currentGroupDateTextBox == GroupEndDateText)
                {
                    // Проверка: дата окончания не может быть раньше даты начала
                    if (selectedDate < groupStartDate)
                    {
                        CustomMessageBox.Show("Дата окончания не может быть раньше даты начала обучения!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }
                    groupEndDate = selectedDate;
                    GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
                }

                GroupDatePickerPopup.IsOpen = false;
            }
        }

        // ==================== НАСТРОЙКА КНОПОК СВЕРТЫВАНИЯ ====================

        private void SetupCollapseButtons()
        {
            CollapseSpecialtiesBtn.Click += (s, e) => ToggleFrameCollapse("Specialties");
            CollapseEventTypesBtn.Click += (s, e) => ToggleFrameCollapse("EventTypes");
            CollapseGroupsBtn.Click += (s, e) => ToggleFrameCollapse("Groups");
            CollapseEmployeesBtn.Click += (s, e) => ToggleFrameCollapse("Employees");
        }

        private void ToggleFrameCollapse(string frameName)
        {
            switch (frameName)
            {
                case "Specialties":
                    isSpecialtiesCollapsed = !isSpecialtiesCollapsed;
                    SpecialtiesContentGrid.Visibility = isSpecialtiesCollapsed ? Visibility.Collapsed : Visibility.Visible;
                    break;
                case "EventTypes":
                    isEventTypesCollapsed = !isEventTypesCollapsed;
                    EventTypesContentGrid.Visibility = isEventTypesCollapsed ? Visibility.Collapsed : Visibility.Visible;
                    break;
                case "Groups":
                    isGroupsCollapsed = !isGroupsCollapsed;
                    GroupsContentGrid.Visibility = isGroupsCollapsed ? Visibility.Collapsed : Visibility.Visible;
                    break;
                case "Employees":
                    isEmployeesCollapsed = !isEmployeesCollapsed;
                    EmployeesContentGrid.Visibility = isEmployeesCollapsed ? Visibility.Collapsed : Visibility.Visible;
                    break;
            }
        }

        // ==================== ЗАГРУЗКА ДАННЫХ ИЗ БД ====================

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
                    }).ToList();
                    RefreshSpecialtiesList();
                    LoadSpecializationsToComboBox();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEventTypesFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_EventTypes_GetAll();
                    allEventTypes = result.Select(r => new EventType
                    {
                        event_type_id = r.event_type_id,
                        type_name = r.type_name
                    }).ToList();
                    RefreshEventTypesList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки видов мероприятий: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadGroupsFromDatabase()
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
                    }).ToList();
                    RefreshGroupsList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEmployeesFromDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Employees_GetAll();
                    allEmployeesList = result.Select(r => new Employee
                    {
                        employee_id = r.employee_id,
                        last_name = r.last_name,
                        first_name = r.first_name,
                        middle_name = r.middle_name,
                        phone = r.phone
                    }).ToList();
                    RefreshEmployeesList();
                    LoadEmployeesToComboBox();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки сотрудников: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadSpecializationsToComboBox()
        {
            GroupSpecialtyComboBox.Items.Clear();
            foreach (var spec in allSpecializations)
            {
                GroupSpecialtyComboBox.Items.Add(new ComboBoxItem
                {
                    Content = spec.spec_name,
                    Tag = spec.specialization_id
                });
            }
            if (GroupSpecialtyComboBox.Items.Count > 0)
                GroupSpecialtyComboBox.SelectedIndex = 0;
        }

        private void LoadEmployeesToComboBox()
        {
            GroupCuratorComboBox.Items.Clear();
            GroupCuratorComboBox.Items.Add(new ComboBoxItem { Content = "Не выбран", Tag = null });
            foreach (var emp in allEmployeesList)
            {
                string fullName = emp.last_name + " " + emp.first_name;
                if (!string.IsNullOrEmpty(emp.middle_name))
                    fullName += " " + emp.middle_name;
                GroupCuratorComboBox.Items.Add(new ComboBoxItem
                {
                    Content = fullName,
                    Tag = emp.employee_id
                });
            }
            GroupCuratorComboBox.SelectedIndex = 0;
        }

        // ==================== ОБНОВЛЕНИЕ СПИСКОВ ====================

        private void RefreshSpecialtiesList()
        {
            SpecialtiesList.Children.Clear();
            foreach (var specialization in allSpecializations)
            {
                CreateSpecialtyItem(specialization);
            }
        }

        private void RefreshEventTypesList()
        {
            EventTypesList.Children.Clear();
            foreach (var eventType in allEventTypes)
            {
                CreateEventTypeItem(eventType);
            }
        }

        private void RefreshGroupsList()
        {
            GroupsList.Children.Clear();

            // Фильтруем группы в зависимости от чекбокса
            var groupsToShow = showArchivedGroups ? allGroups : allGroups.Where(g => g.is_active).ToList();

            foreach (var group in groupsToShow)
            {
                CreateGroupItem(group);
            }
        }

        private void RefreshEmployeesList()
        {
            EmployeesList.Children.Clear();
            foreach (var employee in allEmployeesList)
            {
                CreateEmployeeItem(employee);
            }
        }

        // ==================== СОЗДАНИЕ ЭЛЕМЕНТОВ СПИСКОВ ====================

        private void CreateSpecialtyItem(Specialization specialization)
        {
            var border = new Border();
            if (currentEditingSpecialization != null && currentEditingSpecialization.specialization_id == specialization.specialization_id)
            {
                border.Style = (Style)FindResource("SelectedStudentItemStyle");
            }
            else
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            if (currentEditingSpecialization != null && currentEditingSpecialization.specialization_id == specialization.specialization_id)
            {
                var textBox = new TextBox
                {
                    Text = specialization.spec_name,
                    Style = (Style)FindResource("SearchTextBoxStyle"),
                    Background = Brushes.Transparent,
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 13,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(10, 0, 10, 0),
                    BorderThickness = new Thickness(0)
                };
                Grid.SetColumn(textBox, 0);
                grid.Children.Add(textBox);
            }
            else
            {
                var textBlock = new TextBlock
                {
                    Text = specialization.spec_name,
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 13,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(10, 0, 10, 0)
                };
                Grid.SetColumn(textBlock, 0);
                grid.Children.Add(textBlock);
            }

            var editSaveButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = specialization,
                Margin = new Thickness(5, 0, 5, 0)
            };

            var editSaveImage = new Image
            {
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };

            if (currentEditingSpecialization != null && currentEditingSpecialization.specialization_id == specialization.specialization_id)
            {
                editSaveImage.Source = new BitmapImage(new Uri("pack://application:,,,/Images/saveIcon.png"));
                editSaveButton.ToolTip = "Сохранить изменения";
                editSaveButton.Click += SaveSpecialtyButton_Click;
            }
            else
            {
                editSaveImage.Source = new BitmapImage(new Uri("pack://application:,,,/Images/editIcon.png"));
                editSaveButton.ToolTip = "Редактировать";
                editSaveButton.Click += EditSpecialtyButton_Click;
            }

            editSaveButton.Content = editSaveImage;
            Grid.SetColumn(editSaveButton, 1);
            grid.Children.Add(editSaveButton);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteListItemButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = specialization,
                Margin = new Thickness(0, 0, 5, 0)
            };

            var deleteImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };

            deleteButton.Content = deleteImage;
            deleteButton.ToolTip = "Удалить";
            deleteButton.Click += DeleteSpecialtyButton_Click;
            Grid.SetColumn(deleteButton, 2);
            grid.Children.Add(deleteButton);

            border.Child = grid;
            border.Tag = specialization;
            SpecialtiesList.Children.Add(border);
        }

        private void CreateEventTypeItem(EventType eventType)
        {
            var border = new Border();
            if (currentEditingEventType != null && currentEditingEventType.event_type_id == eventType.event_type_id)
            {
                border.Style = (Style)FindResource("SelectedStudentItemStyle");
            }
            else
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            if (currentEditingEventType != null && currentEditingEventType.event_type_id == eventType.event_type_id)
            {
                var textBox = new TextBox
                {
                    Text = eventType.type_name,
                    Style = (Style)FindResource("SearchTextBoxStyle"),
                    Background = Brushes.Transparent,
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 13,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(10, 0, 10, 0),
                    BorderThickness = new Thickness(0)
                };
                Grid.SetColumn(textBox, 0);
                grid.Children.Add(textBox);
            }
            else
            {
                var textBlock = new TextBlock
                {
                    Text = eventType.type_name,
                    Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                    FontSize = 13,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(10, 0, 10, 0)
                };
                Grid.SetColumn(textBlock, 0);
                grid.Children.Add(textBlock);
            }

            var editSaveButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = eventType,
                Margin = new Thickness(5, 0, 5, 0)
            };

            var editSaveImage = new Image
            {
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };

            if (currentEditingEventType != null && currentEditingEventType.event_type_id == eventType.event_type_id)
            {
                editSaveImage.Source = new BitmapImage(new Uri("pack://application:,,,/Images/saveIcon.png"));
                editSaveButton.ToolTip = "Сохранить изменения";
                editSaveButton.Click += SaveEventTypeButton_Click;
            }
            else
            {
                editSaveImage.Source = new BitmapImage(new Uri("pack://application:,,,/Images/editIcon.png"));
                editSaveButton.ToolTip = "Редактировать";
                editSaveButton.Click += EditEventTypeButton_Click;
            }

            editSaveButton.Content = editSaveImage;
            Grid.SetColumn(editSaveButton, 1);
            grid.Children.Add(editSaveButton);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteListItemButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = eventType,
                Margin = new Thickness(0, 0, 5, 0)
            };

            var deleteImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };

            deleteButton.Content = deleteImage;
            deleteButton.ToolTip = "Удалить";
            deleteButton.Click += DeleteEventTypeButton_Click;
            Grid.SetColumn(deleteButton, 2);
            grid.Children.Add(deleteButton);

            border.Child = grid;
            border.Tag = eventType;
            EventTypesList.Children.Add(border);
        }

        private void CreateGroupItem(Group group)
        {
            var border = new Border();

            // Определяем, является ли группа архивной
            bool isArchived = !group.is_active;

            if (isArchived)
            {
                border.Style = (Style)FindResource("ArchivedUnselectedStudentItemStyle");
            }
            else
            {
                border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            }

            border.Cursor = Cursors.Hand;

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == group.specialization_id);
            string specName = spec?.spec_name ?? "Не указана";

            string curatorName = "Не указан";
            var curator = allEmployeesList.FirstOrDefault(e => e.employee_id == group.curator_id);
            if (curator != null)
            {
                curatorName = curator.last_name + " " + curator.first_name;
                if (!string.IsNullOrEmpty(curator.middle_name))
                    curatorName += " " + curator.middle_name;
            }

            // Добавляем пометку "(архив)" для архивных групп
            string groupDisplayName = group.group_name;
            if (isArchived)
            {
                groupDisplayName = group.group_name + " (архив)";
            }

            var textBlock = new TextBlock
            {
                Text = groupDisplayName + " · " + specName + " · " + curatorName,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 10, 0),
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            Grid.SetColumn(textBlock, 0);
            grid.Children.Add(textBlock);

            var editButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = group,
                Margin = new Thickness(5, 0, 5, 0)
            };
            var editImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/editIcon.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };
            editButton.Content = editImage;
            editButton.ToolTip = "Редактировать";
            editButton.Click += EditGroupButton_Click;
            Grid.SetColumn(editButton, 1);
            grid.Children.Add(editButton);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteListItemButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = group,
                Margin = new Thickness(0, 0, 5, 0)
            };
            var deleteImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };
            deleteButton.Content = deleteImage;
            deleteButton.ToolTip = "Удалить";
            deleteButton.Click += DeleteGroupButton_Click;
            Grid.SetColumn(deleteButton, 2);
            grid.Children.Add(deleteButton);

            border.Child = grid;
            border.Tag = group;
            GroupsList.Children.Add(border);
        }

        private void CreateEmployeeItem(Employee employee)
        {
            var border = new Border();
            border.Style = (Style)FindResource("UnselectedStudentItemStyle");
            border.Cursor = Cursors.Hand;

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            string fullName = employee.last_name + " " + employee.first_name;
            if (!string.IsNullOrEmpty(employee.middle_name))
                fullName += " " + employee.middle_name;
            string phoneInfo = !string.IsNullOrEmpty(employee.phone) ? " · " + employee.phone : "";

            var textBlock = new TextBlock
            {
                Text = fullName + phoneInfo,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 10, 0),
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            Grid.SetColumn(textBlock, 0);
            grid.Children.Add(textBlock);

            var editButton = new Button
            {
                Style = (Style)FindResource("StudentSelectionButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = employee,
                Margin = new Thickness(5, 0, 5, 0)
            };
            var editImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/editIcon.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };
            editButton.Content = editImage;
            editButton.ToolTip = "Редактировать";
            editButton.Click += EditEmployeeButton_Click;
            Grid.SetColumn(editButton, 1);
            grid.Children.Add(editButton);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteListItemButtonStyle"),
                Width = 27,
                Height = 27,
                Tag = employee,
                Margin = new Thickness(0, 0, 5, 0)
            };
            var deleteImage = new Image
            {
                Source = new BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
                Stretch = Stretch.Uniform,
                Width = 15,
                Height = 15
            };
            deleteButton.Content = deleteImage;
            deleteButton.ToolTip = "Удалить";
            deleteButton.Click += DeleteEmployeeButton_Click;
            Grid.SetColumn(deleteButton, 2);
            grid.Children.Add(deleteButton);

            border.Child = grid;
            border.Tag = employee;
            EmployeesList.Children.Add(border);
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ СПЕЦИАЛЬНОСТЕЙ ====================

        private void AddSpecialtyButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(SpecialtyTextBox.Text))
            {
                CustomMessageBox.Show("Введите название специальности", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string newName = SpecialtyTextBox.Text.Trim();

            // Проверка на дубликат
            if (allSpecializations.Any(s => s.spec_name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
            {
                CustomMessageBox.Show($"Специальность \"{newName}\" уже существует!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var outputParam = new ObjectParameter("specialization_id", typeof(int));
                    context.usp_Specializations_Insert(newName, outputParam);
                    context.SaveChanges();

                    LoadSpecializationsFromDatabase();
                    SpecialtyTextBox.Text = "";
                    SpecialtyTextBox.Focus();

                    CustomMessageBox.Show("Специальность успешно добавлена", "Успешно",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                string errorMsg = ex.InnerException?.Message ?? ex.Message;
                if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                {
                    CustomMessageBox.Show($"Специальность \"{newName}\" уже существует в базе данных!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
                else
                {
                    CustomMessageBox.Show("Ошибка добавления специальности: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void EditSpecialtyButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Specialization specialization)
            {
                currentEditingSpecialization = specialization;
                RefreshSpecialtiesList();
            }
        }

        private void SaveSpecialtyButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Specialization specialization && currentEditingSpecialization != null)
            {
                try
                {
                    var border = button.Parent as Grid;
                    if (border != null && border.Children[0] is TextBox textBox)
                    {
                        string newName = textBox.Text.Trim();
                        if (string.IsNullOrWhiteSpace(newName))
                        {
                            CustomMessageBox.Show("Название специальности не может быть пустым", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                            return;
                        }

                        if (newName.Equals(specialization.spec_name, StringComparison.OrdinalIgnoreCase))
                        {
                            currentEditingSpecialization = null;
                            LoadSpecializationsFromDatabase();
                            return;
                        }

                        // Проверка на дубликат
                        if (allSpecializations.Any(s => s.specialization_id != specialization.specialization_id &&
                                                        s.spec_name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                        {
                            CustomMessageBox.Show($"Специальность \"{newName}\" уже существует!", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                            return;
                        }

                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_Specializations_Update(specialization.specialization_id, newName);
                            context.SaveChanges();

                            currentEditingSpecialization = null;
                            LoadSpecializationsFromDatabase();

                            CustomMessageBox.Show("Специальность успешно обновлена", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                }
                catch (Exception ex)
                {
                    string errorMsg = ex.InnerException?.Message ?? ex.Message;
                    if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                    {
                        CustomMessageBox.Show($"Специальность с таким названием уже существует!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    }
                    else
                    {
                        CustomMessageBox.Show("Ошибка обновления специальности: " + ex.Message, "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    }
                }
            }
        }

        private void DeleteSpecialtyButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Specialization specialization)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить специальность \"" + specialization.spec_name + "\"?\n\nВнимание: Это действие нельзя отменить.",
                    "Подтверждение удаления", CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_Specializations_Delete(specialization.specialization_id);
                            context.SaveChanges();

                            if (currentEditingSpecialization != null && currentEditingSpecialization.specialization_id == specialization.specialization_id)
                            {
                                currentEditingSpecialization = null;
                            }
                            LoadSpecializationsFromDatabase();

                            CustomMessageBox.Show("Специальность успешно удалена", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                    catch (Exception ex)
                    {
                        string errorMsg = ex.InnerException?.Message ?? ex.Message;

                        if (errorMsg.Contains("REFERENCE") || errorMsg.Contains("foreign key") || errorMsg.Contains("FK_"))
                        {
                            CustomMessageBox.Show("Невозможно удалить специальность, так как существуют студенты или группы, привязанные к ней.",
                                "Ошибка удаления",
                                CustomMessageBoxButton.OK,
                                CustomMessageBoxIcon.Warning);
                        }
                        else
                        {
                            CustomMessageBox.Show("Ошибка удаления специальности: " + errorMsg, "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                        }
                    }
                }
            }
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ ТИПОВ МЕРОПРИЯТИЙ ====================

        private void AddEventTypeButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(EventTypeTextBox.Text))
            {
                CustomMessageBox.Show("Введите название вида мероприятия", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string newName = EventTypeTextBox.Text.Trim();

            // Проверка на дубликат
            if (allEventTypes.Any(et => et.type_name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
            {
                CustomMessageBox.Show($"Вид мероприятия \"{newName}\" уже существует!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var outputParam = new ObjectParameter("event_type_id", typeof(int));
                    context.usp_EventTypes_Insert(newName, outputParam);
                    context.SaveChanges();

                    LoadEventTypesFromDatabase();
                    EventTypeTextBox.Text = "";

                    CustomMessageBox.Show("Вид мероприятия успешно добавлен", "Успешно",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                string errorMsg = ex.InnerException?.Message ?? ex.Message;
                if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                {
                    CustomMessageBox.Show($"Вид мероприятия \"{newName}\" уже существует в базе данных!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
                else
                {
                    CustomMessageBox.Show("Ошибка добавления вида мероприятия: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void EditEventTypeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is EventType eventType)
            {
                currentEditingEventType = eventType;
                RefreshEventTypesList();
            }
        }

        private void SaveEventTypeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is EventType eventType && currentEditingEventType != null)
            {
                try
                {
                    var border = button.Parent as Grid;
                    if (border != null && border.Children[0] is TextBox textBox)
                    {
                        string newName = textBox.Text.Trim();
                        if (string.IsNullOrWhiteSpace(newName))
                        {
                            CustomMessageBox.Show("Название вида мероприятия не может быть пустым", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                            return;
                        }

                        if (newName.Equals(eventType.type_name, StringComparison.OrdinalIgnoreCase))
                        {
                            currentEditingEventType = null;
                            LoadEventTypesFromDatabase();
                            return;
                        }

                        // Проверка на дубликат
                        if (allEventTypes.Any(et => et.event_type_id != eventType.event_type_id &&
                                                     et.type_name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                        {
                            CustomMessageBox.Show($"Вид мероприятия \"{newName}\" уже существует!", "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                            return;
                        }

                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_EventTypes_Update(eventType.event_type_id, newName);
                            context.SaveChanges();

                            currentEditingEventType = null;
                            LoadEventTypesFromDatabase();

                            CustomMessageBox.Show("Вид мероприятия успешно обновлен", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                }
                catch (Exception ex)
                {
                    string errorMsg = ex.InnerException?.Message ?? ex.Message;
                    if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                    {
                        CustomMessageBox.Show($"Вид мероприятия с таким названием уже существует!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    }
                    else
                    {
                        CustomMessageBox.Show("Ошибка обновления вида мероприятия: " + ex.Message, "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    }
                }
            }
        }

        private void DeleteEventTypeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is EventType eventType)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить вид мероприятия \"" + eventType.type_name + "\"?\n\nВнимание: Это действие нельзя отменить.",
                    "Подтверждение удаления", CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_EventTypes_Delete(eventType.event_type_id);
                            context.SaveChanges();

                            if (currentEditingEventType != null && currentEditingEventType.event_type_id == eventType.event_type_id)
                            {
                                currentEditingEventType = null;
                            }
                            LoadEventTypesFromDatabase();

                            CustomMessageBox.Show("Вид мероприятия успешно удален", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                    catch (Exception ex)
                    {
                        string errorMsg = ex.InnerException?.Message ?? ex.Message;

                        if (errorMsg.Contains("REFERENCE") || errorMsg.Contains("foreign key") || errorMsg.Contains("FK_"))
                        {
                            CustomMessageBox.Show("Невозможно удалить вид мероприятия, так как существуют мероприятия, привязанные к нему.\n\nСначала удалите или переназначьте тип у всех мероприятий, использующих данный вид.",
                                "Ошибка удаления",
                                CustomMessageBoxButton.OK,
                                CustomMessageBoxIcon.Warning);
                        }
                        else
                        {
                            CustomMessageBox.Show("Ошибка удаления вида мероприятия: " + errorMsg, "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                        }
                    }
                }
            }
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ ГРУПП ====================

        // Определяет дату начала и окончания обучения группы на основе номера группы и специальности
        private (DateTime admissionDate, DateTime graduationDate, bool isActive) CalculateGroupDates(string groupNumber, int specializationId, int? currentStartYear = null)
        {
            if (string.IsNullOrWhiteSpace(groupNumber) || groupNumber.Length != 3)
                throw new ArgumentException("Номер группы должен состоять из 3 цифр");

            int firstDigit = int.Parse(groupNumber[0].ToString());
            int secondDigit = int.Parse(groupNumber[1].ToString());

            int currentYear = DateTime.Now.Year;
            int marchYear = DateTime.Now.Month >= 9 ? currentYear : currentYear - 1;
            int startYear = currentStartYear ?? marchYear;

            int yearsOffset = 0;
            switch (firstDigit)
            {
                case 2: yearsOffset = 2022; break;
                case 3: yearsOffset = 2023; break;
                case 4: yearsOffset = 2024; break;
                case 5: yearsOffset = 2025; break;
                default: yearsOffset = startYear; break;
            }

            int actualStartYear;
            if (firstDigit >= 2 && firstDigit <= 9)
                actualStartYear = startYear - (startYear - yearsOffset);
            else
                actualStartYear = startYear;

            var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == specializationId);
            bool isSpecializationT = spec != null && spec.spec_name.Contains("Разработка и сопровождение программного обеспечения информационных систем");

            int studyDurationYears;
            if (isSpecializationT && secondDigit == 9)
                studyDurationYears = 4;
            else if (isSpecializationT && secondDigit == 1)
                studyDurationYears = 3;
            else
                studyDurationYears = 3;

            DateTime admissionDate = new DateTime(actualStartYear, 9, 1);
            DateTime graduationDate = new DateTime(actualStartYear + studyDurationYears, 7, 1);

            bool isActive = graduationDate >= DateTime.Now.Date;

            // Если группа уже должна быть выпущена и текущий год больше года выпуска + 1, делаем неактивной
            if (DateTime.Now.Year > graduationDate.Year + 1)
                isActive = false;

            return (admissionDate, graduationDate, isActive);
        }

        // Получение ID специальности по букве группы
        private int GetSpecializationIdByGroupLetter(string letter)
        {
            var spec = specializationLetterMap.FirstOrDefault(x => x.Value == letter);
            if (!string.IsNullOrEmpty(spec.Key))
            {
                var foundSpec = allSpecializations.FirstOrDefault(s => s.spec_name == spec.Key);
                if (foundSpec != null)
                    return foundSpec.specialization_id;
            }
            return 0;
        }

        // Определение буквы группы по выбранной специальности
        private string GetGroupLetterBySpecializationId(int specializationId)
        {
            var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == specializationId);
            if (spec != null && specializationLetterMap.TryGetValue(spec.spec_name, out string letter))
                return letter;
            return "";
        }

        // Валидация номера группы и его соответствие специальности
        private bool ValidateGroupNumber(string groupNumber, int specializationId, out string errorMessage)
        {
            errorMessage = "";

            if (groupNumber.Length != 3 || !int.TryParse(groupNumber, out _))
            {
                errorMessage = "Номер группы должен состоять из 3 цифр (например: 291)";
                return false;
            }

            int firstDigit = int.Parse(groupNumber[0].ToString());
            if (firstDigit < 1 || firstDigit > 5)
            {
                errorMessage = "Первая цифра номера группы должна быть от 1 до 5 (год поступления)";
                return false;
            }

            var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == specializationId);
            bool isSpecializationT = spec != null && spec.spec_name.Contains("Разработка и сопровождение программного обеспечения");

            int secondDigit = int.Parse(groupNumber[1].ToString());
            if (isSpecializationT && secondDigit != 9 && secondDigit != 1)
            {
                errorMessage = "Для специальности 'Разработка и сопровождение ПО' вторая цифра должна быть 9 (4 года) или 1 (3 года)";
                return false;
            }

            return true;
        }

        private void UpdateGroupLetter()
        {
            if (GroupSpecialtyComboBox.SelectedItem is ComboBoxItem selectedItem && selectedItem.Tag != null)
            {
                int specId = (int)selectedItem.Tag;
                var spec = allSpecializations.FirstOrDefault(s => s.specialization_id == specId);
                if (spec != null && specializationLetterMap.TryGetValue(spec.spec_name, out string letter))
                {
                    currentGroupLetter = letter;
                    GroupLetterTextBox.Text = currentGroupLetter;
                    return;
                }
            }
            GroupLetterTextBox.Text = "?";
            currentGroupLetter = "";
        }

        private void GroupSpecialtyComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            UpdateGroupLetter();
        }

        private void EditGroupButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Group group)
            {
                currentEditingGroup = group;

                GroupFormTitle.Text = "Редактировать группу";
                AddGroupButton.Visibility = Visibility.Collapsed;
                SaveGroupButton.Visibility = Visibility.Visible;
                CancelGroupEditButton.Visibility = Visibility.Visible;

                var specItem = GroupSpecialtyComboBox.Items.Cast<ComboBoxItem>().FirstOrDefault(item => (int)item.Tag == group.specialization_id);
                if (specItem != null)
                {
                    GroupSpecialtyComboBox.SelectedItem = specItem;
                }

                string groupName = group.group_name;
                if (groupName.Contains("-"))
                {
                    string[] parts = groupName.Split('-');
                    if (parts.Length == 2)
                    {
                        GroupLetterTextBox.Text = parts[0];
                        GroupNumberTextBox.Text = parts[1];
                        currentGroupLetter = parts[0];
                    }
                }

                // Загрузка дат из группы
                if (group.start_year.HasValue)
                {
                    groupStartDate = new DateTime(group.start_year.Value, 9, 1);
                    GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
                }
                else
                {
                    groupStartDate = DateTime.Now;
                    GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
                }

                if (group.end_year.HasValue)
                {
                    groupEndDate = new DateTime(group.end_year.Value, 7, 1);
                    GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
                }
                else
                {
                    groupEndDate = DateTime.Now.AddYears(3);
                    GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
                }

                if (group.curator_id.HasValue)
                {
                    var curatorItem = GroupCuratorComboBox.Items.Cast<ComboBoxItem>().FirstOrDefault(item => item.Tag != null && (int)item.Tag == group.curator_id.Value);
                    if (curatorItem != null)
                    {
                        GroupCuratorComboBox.SelectedItem = curatorItem;
                    }
                    else
                    {
                        GroupCuratorComboBox.SelectedIndex = 0;
                    }
                }
                else
                {
                    GroupCuratorComboBox.SelectedIndex = 0;
                }
            }
        }
        private void SaveGroupButton_Click(object sender, RoutedEventArgs e)
        {
            if (currentEditingGroup == null)
            {
                CustomMessageBox.Show("Ошибка: не выбрана группа для редактирования", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                return;
            }

            if (GroupSpecialtyComboBox.SelectedItem == null)
            {
                CustomMessageBox.Show("Выберите специальность", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            ComboBoxItem specItem = GroupSpecialtyComboBox.SelectedItem as ComboBoxItem;
            if (specItem == null || specItem.Tag == null)
            {
                CustomMessageBox.Show("Выберите специальность", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(GroupNumberTextBox.Text))
            {
                CustomMessageBox.Show("Введите номер группы (три цифры)", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string groupNumber = GroupNumberTextBox.Text.Trim();
            int specializationId = (int)specItem.Tag;

            string validationError;
            if (!ValidateGroupNumber(groupNumber, specializationId, out validationError))
            {
                CustomMessageBox.Show(validationError, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrEmpty(currentGroupLetter))
            {
                CustomMessageBox.Show("Не удалось определить букву для выбранной специальности", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string newGroupName = currentGroupLetter + "-" + groupNumber;
            int? curatorId = null;

            ComboBoxItem curatorItem = GroupCuratorComboBox.SelectedItem as ComboBoxItem;
            if (curatorItem != null && curatorItem.Tag != null)
            {
                curatorId = (int)curatorItem.Tag;
            }

            // Валидация дат
            if (groupStartDate >= groupEndDate)
            {
                CustomMessageBox.Show("Дата начала обучения должна быть раньше даты окончания!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            // СОХРАНЯЕМ ДАТЫ ДЛЯ СООБЩЕНИЯ ДО ВЫЗОВА ResetGroupForm()
            DateTime savedStartDate = groupStartDate;
            DateTime savedEndDate = groupEndDate;

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // Проверка на дубликат группы с таким же названием и годом начала (исключая текущую группу)
                    bool exists = context.Groups.Any(g => g.group_id != currentEditingGroup.group_id &&
                                                          g.group_name == newGroupName &&
                                                          g.start_year == groupStartDate.Year);
                    if (exists)
                    {
                        CustomMessageBox.Show($"Группа \"{newGroupName}\" с годом набора {groupStartDate.Year} уже существует!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }

                    // Используем РУЧНЫЕ даты из формы
                    bool newIsActive = groupEndDate >= DateTime.Now.Date;

                    context.usp_Groups_Update(
                        currentEditingGroup.group_id,
                        newGroupName,
                        specializationId,
                        curatorId,
                        newIsActive,
                        groupStartDate.Year
                    );
                    context.SaveChanges();

                    var groupToUpdate = context.Groups.Find(currentEditingGroup.group_id);
                    if (groupToUpdate != null)
                    {
                        groupToUpdate.end_year = groupEndDate.Year;
                        context.SaveChanges();
                    }

                    ResetGroupForm();
                    LoadGroupsFromDatabase();

                    // Используем сохраненные даты для сообщения
                    CustomMessageBox.Show($"Группа успешно обновлена\n" +
                        $"Дата начала: {savedStartDate:dd.MM.yyyy}\n" +
                        $"Дата окончания: {savedEndDate:dd.MM.yyyy}",
                        "Успешно", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка обновления группы: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void CancelGroupEditButton_Click(object sender, RoutedEventArgs e)
        {
            ResetGroupForm();
        }

        private void ResetGroupForm()
        {
            currentEditingGroup = null;
            GroupFormTitle.Text = "Добавить новую группу";
            AddGroupButton.Visibility = Visibility.Visible;
            SaveGroupButton.Visibility = Visibility.Collapsed;
            CancelGroupEditButton.Visibility = Visibility.Collapsed;

            GroupSpecialtyComboBox.SelectedIndex = 0;
            GroupNumberTextBox.Text = "";
            GroupCuratorComboBox.SelectedIndex = 0;
            GroupLetterTextBox.Text = "";
            currentGroupLetter = "";

            // Сброс дат к значениям по умолчанию (на основе текущей даты)
            groupStartDate = new DateTime(DateTime.Now.Year, 9, 1);
            groupEndDate = new DateTime(DateTime.Now.Year + 3, 7, 1);
            GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
            GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
        }

        private void AddGroupButton_Click(object sender, RoutedEventArgs e)
        {
            if (GroupSpecialtyComboBox.SelectedItem == null)
            {
                CustomMessageBox.Show("Выберите специальность", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            ComboBoxItem specItem = GroupSpecialtyComboBox.SelectedItem as ComboBoxItem;
            if (specItem == null || specItem.Tag == null)
            {
                CustomMessageBox.Show("Выберите специальность", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(GroupNumberTextBox.Text))
            {
                CustomMessageBox.Show("Введите номер группы (три цифры)", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string groupNumber = GroupNumberTextBox.Text.Trim();
            int specializationId = (int)specItem.Tag;

            string validationError;
            if (!ValidateGroupNumber(groupNumber, specializationId, out validationError))
            {
                CustomMessageBox.Show(validationError, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrEmpty(currentGroupLetter))
            {
                CustomMessageBox.Show("Не удалось определить букву для выбранной специальности", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string groupName = currentGroupLetter + "-" + groupNumber;
            int? curatorId = null;

            ComboBoxItem curatorItem = GroupCuratorComboBox.SelectedItem as ComboBoxItem;
            if (curatorItem != null && curatorItem.Tag != null)
            {
                curatorId = (int)curatorItem.Tag;
            }

            // Валидация дат
            if (groupStartDate >= groupEndDate)
            {
                CustomMessageBox.Show("Дата начала обучения должна быть раньше даты окончания!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // Проверка на существование группы с таким же названием и годом начала
                    bool exists = context.Groups.Any(g => g.group_name == groupName && g.start_year == groupStartDate.Year);
                    if (exists)
                    {
                        CustomMessageBox.Show($"Группа \"{groupName}\" с годом набора {groupStartDate.Year} уже существует!", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }

                    bool isActive = groupEndDate >= DateTime.Now.Date;

                    var outputParam = new ObjectParameter("group_id", typeof(int));
                    context.usp_Groups_Insert(groupName, specializationId, curatorId, groupStartDate.Year, outputParam);
                    context.SaveChanges();

                    int newGroupId = (int)outputParam.Value;

                    // Обновляем даты окончания и активность группы
                    var groupToUpdate = context.Groups.Find(newGroupId);
                    if (groupToUpdate != null)
                    {
                        groupToUpdate.end_year = groupEndDate.Year;
                        groupToUpdate.is_active = isActive;
                        context.SaveChanges();
                    }

                    LoadGroupsFromDatabase();

                    // Сохраняем даты для сообщения перед сбросом формы
                    DateTime startDateForMessage = groupStartDate;
                    DateTime endDateForMessage = groupEndDate;

                    ResetGroupForm();

                    CustomMessageBox.Show($"Группа \"{groupName}\" успешно добавлена\n" +
                        $"Дата начала: {startDateForMessage:dd.MM.yyyy}\n" +
                        $"Дата окончания: {endDateForMessage:dd.MM.yyyy}",
                        "Успешно", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка добавления группы: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void DeleteGroupButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Group group)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить группу \"" + group.group_name + "\"?\n\nВнимание: Это действие нельзя отменить.",
                    "Подтверждение удаления", CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_Groups_Delete(group.group_id);
                            context.SaveChanges();

                            if (currentEditingGroup != null && currentEditingGroup.group_id == group.group_id)
                            {
                                ResetGroupForm();
                            }
                            LoadGroupsFromDatabase();

                            CustomMessageBox.Show("Группа успешно удалена", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                    catch (Exception ex)
                    {
                        string errorMsg = ex.InnerException?.Message ?? ex.Message;

                        if (errorMsg.Contains("REFERENCE") || errorMsg.Contains("foreign key") || errorMsg.Contains("FK_"))
                        {
                            CustomMessageBox.Show("Невозможно удалить группу, так как существуют студенты или мероприятия, привязанные к ней.\n\nСначала удалите или переназначьте связанные записи.",
                                "Ошибка удаления",
                                CustomMessageBoxButton.OK,
                                CustomMessageBoxIcon.Warning);
                        }
                        else
                        {
                            CustomMessageBox.Show("Ошибка удаления группы: " + errorMsg, "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                        }
                    }
                }
            }
        }

        // Обновляет активность всех групп на основе текущей даты
        private void UpdateAllGroupsActivity()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var allGroupsList = context.Groups.ToList();
                    bool anyChanges = false;

                    foreach (var group in allGroupsList)
                    {
                        if (group.end_year.HasValue)
                        {
                            DateTime graduationDate = new DateTime(group.end_year.Value, 7, 1);
                            bool shouldBeActive = graduationDate >= DateTime.Now.Date;

                            if (group.is_active != shouldBeActive)
                            {
                                group.is_active = shouldBeActive;
                                anyChanges = true;
                            }
                        }
                    }

                    if (anyChanges)
                        context.SaveChanges();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Ошибка обновления активности групп: " + ex.Message);
            }
        }

        private void ReturnToPreviousPageButton_Click(object sender, RoutedEventArgs e)
        {
            if (isFromAddEditGroupEventPage && App.Current.Properties.Contains("ReturnToPage"))
            {
                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                {
                    int eventId = App.Current.Properties.Contains("ReturnEventId") ? (int)App.Current.Properties["ReturnEventId"] : 0;
                    AddEditGroupEventPage targetPage = eventId > 0 ? new AddEditGroupEventPage(eventId) : new AddEditGroupEventPage();
                    targetPage.SetIsLoadingFromSettings(true);
                    mainWindow.MainFrame.Navigate(targetPage);
                    mainWindow.UpdateActiveMenuButton("EducationalEvents");
                    mainWindow.LockMenu(true);
                    App.Current.Properties.Remove("ReturnToPage");
                    App.Current.Properties.Remove("ReturnEventId");
                }
            }
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ СОТРУДНИКОВ ====================

        private bool IsEmployeeExists(string lastName, string firstName, string middleName, string phone, int? excludeEmployeeId = null)
        {
            return allEmployeesList.Any(e =>
                (excludeEmployeeId == null || e.employee_id != excludeEmployeeId) &&
                e.last_name.Equals(lastName, StringComparison.OrdinalIgnoreCase) &&
                e.first_name.Equals(firstName, StringComparison.OrdinalIgnoreCase) &&
                ((e.middle_name ?? "") == (middleName ?? "")) &&
                (string.IsNullOrEmpty(phone) || e.phone == phone));
        }

        private void AddEmployeeButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(EmployeeFullNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите ФИО сотрудника (Фамилия Имя Отчество через пробел)", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string fullName = EmployeeFullNameTextBox.Text.Trim();
            string[] nameParts = fullName.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);

            string lastName = nameParts.Length > 0 ? nameParts[0] : "";
            string firstName = nameParts.Length > 1 ? nameParts[1] : "";
            string middleName = nameParts.Length > 2 ? nameParts[2] : "";

            if (string.IsNullOrEmpty(lastName) || string.IsNullOrEmpty(firstName))
            {
                CustomMessageBox.Show("Введите как минимум фамилию и имя (Фамилия Имя)", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string phone = string.IsNullOrWhiteSpace(EmployeePhoneTextBox.Text) ? null : EmployeePhoneTextBox.Text.Trim();

            // Проверка на существование такого же сотрудника
            if (IsEmployeeExists(lastName, firstName, middleName, phone))
            {
                CustomMessageBox.Show($"Сотрудник с ФИО \"{lastName} {firstName} {middleName}\" уже существует в базе данных!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var outputParam = new ObjectParameter("employee_id", typeof(int));
                    context.usp_Employees_Insert(lastName, firstName, string.IsNullOrEmpty(middleName) ? null : middleName, phone, outputParam);
                    context.SaveChanges();

                    LoadEmployeesFromDatabase();
                    EmployeeFullNameTextBox.Text = "";
                    EmployeePhoneTextBox.Text = "";

                    CustomMessageBox.Show("Сотрудник успешно добавлен", "Успешно",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                string errorMsg = ex.InnerException?.Message ?? ex.Message;
                if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                {
                    CustomMessageBox.Show("Сотрудник с такими данными уже существует в базе данных!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
                else
                {
                    CustomMessageBox.Show("Ошибка добавления сотрудника: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void EditEmployeeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Employee employee)
            {
                currentEditingEmployee = employee;

                EmployeeFormTitle.Text = "Редактировать сотрудника";
                AddEmployeeButton.Visibility = Visibility.Collapsed;
                SaveEmployeeButton.Visibility = Visibility.Visible;
                CancelEmployeeEditButton.Visibility = Visibility.Visible;

                string fullName = employee.last_name + " " + employee.first_name;
                if (!string.IsNullOrEmpty(employee.middle_name))
                    fullName += " " + employee.middle_name;
                EmployeeFullNameTextBox.Text = fullName.Trim();
                EmployeePhoneTextBox.Text = employee.phone;
            }
        }

        private void SaveEmployeeButton_Click(object sender, RoutedEventArgs e)
        {
            if (currentEditingEmployee == null)
            {
                CustomMessageBox.Show("Ошибка: не выбран сотрудник для редактирования", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                return;
            }

            if (string.IsNullOrWhiteSpace(EmployeeFullNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите ФИО сотрудника", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string fullName = EmployeeFullNameTextBox.Text.Trim();
            string[] nameParts = fullName.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);

            string lastName = nameParts.Length > 0 ? nameParts[0] : currentEditingEmployee.last_name;
            string firstName = nameParts.Length > 1 ? nameParts[1] : currentEditingEmployee.first_name;
            string middleName = nameParts.Length > 2 ? nameParts[2] : currentEditingEmployee.middle_name;

            if (string.IsNullOrEmpty(lastName) || string.IsNullOrEmpty(firstName))
            {
                CustomMessageBox.Show("Введите как минимум фамилию и имя (Фамилия Имя)", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            string phone = string.IsNullOrWhiteSpace(EmployeePhoneTextBox.Text) ? null : EmployeePhoneTextBox.Text.Trim();

            // Проверка на существование такого же сотрудника (исключая текущего)
            if (IsEmployeeExists(lastName, firstName, middleName, phone, currentEditingEmployee.employee_id))
            {
                CustomMessageBox.Show($"Сотрудник с ФИО \"{lastName} {firstName} {middleName}\" уже существует в базе данных!", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    context.usp_Employees_Update(currentEditingEmployee.employee_id, lastName, firstName,
                        string.IsNullOrEmpty(middleName) ? null : middleName, phone);
                    context.SaveChanges();

                    ResetEmployeeForm();
                    LoadEmployeesFromDatabase();
                    LoadEmployeesToComboBox();

                    CustomMessageBox.Show("Данные сотрудника обновлены", "Успешно",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                string errorMsg = ex.InnerException?.Message ?? ex.Message;
                if (errorMsg.Contains("UNIQUE") || errorMsg.Contains("duplicate"))
                {
                    CustomMessageBox.Show("Сотрудник с такими данными уже существует в базе данных!", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                }
                else
                {
                    CustomMessageBox.Show("Ошибка обновления сотрудника: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void CancelEmployeeEditButton_Click(object sender, RoutedEventArgs e)
        {
            ResetEmployeeForm();
        }

        private void ResetEmployeeForm()
        {
            currentEditingEmployee = null;
            EmployeeFormTitle.Text = "Добавить сотрудника";
            AddEmployeeButton.Visibility = Visibility.Visible;
            SaveEmployeeButton.Visibility = Visibility.Collapsed;
            CancelEmployeeEditButton.Visibility = Visibility.Collapsed;

            EmployeeFullNameTextBox.Text = "";
            EmployeePhoneTextBox.Text = "";
        }

        private void DeleteEmployeeButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Employee employee)
            {
                // Проверка, является ли сотрудник куратором какой-либо группы
                bool isCurator = allGroups.Any(g => g.curator_id == employee.employee_id);

                string warningMessage = isCurator
                    ? $"Вы уверены, что хотите удалить сотрудника \"{employee.last_name} {employee.first_name}\"?\n\nВНИМАНИЕ: Этот сотрудник является куратором группы. При удалении связь с группой будет потеряна.\n\nЭто действие нельзя отменить."
                    : $"Вы уверены, что хотите удалить сотрудника \"{employee.last_name} {employee.first_name}\"?\n\nВнимание: Это действие нельзя отменить.";

                var result = CustomMessageBox.Show(warningMessage,
                    "Подтверждение удаления", CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Warning);

                if (result == CustomMessageBoxResult.Yes)
                {
                    try
                    {
                        using (var context = new GenioStudentsEntities())
                        {
                            context.usp_Employees_Delete(employee.employee_id);
                            context.SaveChanges();

                            if (currentEditingEmployee != null && currentEditingEmployee.employee_id == employee.employee_id)
                            {
                                ResetEmployeeForm();
                            }
                            LoadEmployeesFromDatabase();
                            LoadEmployeesToComboBox();

                            CustomMessageBox.Show("Сотрудник успешно удален", "Успешно",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                        }
                    }
                    catch (Exception ex)
                    {
                        string errorMsg = ex.InnerException?.Message ?? ex.Message;
                        if (errorMsg.Contains("REFERENCE") || errorMsg.Contains("foreign key") || errorMsg.Contains("FK_"))
                        {
                            CustomMessageBox.Show("Невозможно удалить сотрудника, так как он связан с другими записями в базе данных.", "Ошибка удаления",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        }
                        else
                        {
                            CustomMessageBox.Show("Ошибка удаления сотрудника: " + errorMsg, "Ошибка",
                                CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                        }
                    }
                }
            }
        }

        // ==================== ВСПОМОГАТЕЛЬНЫЕ МЕТОДЫ ====================

        private void SpecialtyTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter) AddSpecialtyButton_Click(sender, e);
        }

        private void EventTypeTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter) AddEventTypeButton_Click(sender, e);
        }

        private void GroupNumberTextBox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            foreach (char c in e.Text)
            {
                if (!char.IsDigit(c))
                {
                    e.Handled = true;
                    return;
                }
            }
        }

        // ==================== ОЧИСТКА ФОРМ ====================

        private void ClearSpecialtyButton_Click(object sender, RoutedEventArgs e)
        {
            SpecialtyTextBox.Text = "";
            SpecialtyTextBox.Focus();
        }

        private void ClearEventTypeButton_Click(object sender, RoutedEventArgs e)
        {
            EventTypeTextBox.Text = "";
            EventTypeTextBox.Focus();
        }

        private void ClearGroupFormButton_Click(object sender, RoutedEventArgs e)
        {
            if (currentEditingGroup != null)
            {
                ResetGroupForm();
            }
            else
            {
                GroupSpecialtyComboBox.SelectedIndex = 0;
                GroupNumberTextBox.Text = "";
                GroupCuratorComboBox.SelectedIndex = 0;
                GroupLetterTextBox.Text = "";
                currentGroupLetter = "";

                // Сброс дат к автоматически рассчитанным
                if (!string.IsNullOrWhiteSpace(GroupNumberTextBox.Text) && GroupNumberTextBox.Text.Length == 3)
                {
                    UpdateDatesFromGroupNumber();
                }
                else
                {
                    groupStartDate = DateTime.Now;
                    groupEndDate = DateTime.Now.AddYears(3);
                    GroupStartDateText.Text = groupStartDate.ToString("dd.MM.yyyy");
                    GroupEndDateText.Text = groupEndDate.ToString("dd.MM.yyyy");
                }
            }
        }
        private void ClearEmployeeFormButton_Click(object sender, RoutedEventArgs e)
        {
            if (currentEditingEmployee != null)
            {
                ResetEmployeeForm();
            }
            else
            {
                EmployeeFullNameTextBox.Text = "";
                EmployeePhoneTextBox.Text = "";
            }
        }

        // ==================== ОБРАБОТЧИКИ ДЛЯ АРХИВНЫХ ГРУПП ====================

        private void ShowArchivedGroupsCheckBox_Checked(object sender, RoutedEventArgs e)
        {
            showArchivedGroups = true;
            RefreshGroupsList();
        }

        private void ShowArchivedGroupsCheckBox_Unchecked(object sender, RoutedEventArgs e)
        {
            showArchivedGroups = false;
            RefreshGroupsList();
        }
    }
}