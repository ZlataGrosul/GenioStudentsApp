using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data.Entity;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace GenioStudentsApp
{
    public partial class AddEditGroupEventPage : Page
    {
        private int eventId = 0;
        private bool isEditMode = false;
        private List<Group> allGroups = new List<Group>();
        private ObservableCollection<GroupEvent> groupParticipations = new ObservableCollection<GroupEvent>();
        private Group selectedGroupForResult = null;
        private Dictionary<int, string> specializationsDict = new Dictionary<int, string>();
        private Dictionary<int, Employee> curatorsDict = new Dictionary<int, Employee>();
        private ObservableCollection<Employee> selectedCurators = new ObservableCollection<Employee>();
        private List<EventType> eventTypes = new List<EventType>();
        private bool isLoadingFromSettings = false;
        private string tempDataPath = "";

        private class SavedEventData
        {
            public string EventName { get; set; }
            public string EventDate { get; set; }
            public string EventLocation { get; set; }
            public string EventNominations { get; set; }
            public string EventLevel { get; set; }
            public int? EventTypeId { get; set; }
            public List<SavedParticipation> Participations { get; set; } = new List<SavedParticipation>();
            public List<SavedCurator> SelectedCurators { get; set; } = new List<SavedCurator>();
        }

        private class SavedParticipation
        {
            public int GroupId { get; set; }
            public string Result { get; set; }
            public string GroupName { get; set; }
            public int? SpecializationId { get; set; }
            public int? CuratorId { get; set; }
        }

        private class SavedCurator
        {
            public int EmployeeId { get; set; }
            public string LastName { get; set; }
            public string FirstName { get; set; }
            public string MiddleName { get; set; }
            public string Phone { get; set; }
        }

        public AddEditGroupEventPage()
        {
            InitializeComponent();
            this.eventId = 0;
            this.isEditMode = false;
            Loaded += AddEditGroupEventPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
            GroupResultTextBox.TextChanged += OnGroupResultTextChanged;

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

        public AddEditGroupEventPage(int eventId)
        {
            InitializeComponent();
            this.eventId = eventId;
            this.isEditMode = true;
            Loaded += AddEditGroupEventPage_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
            GroupResultTextBox.TextChanged += OnGroupResultTextChanged;
        }

        private string GetTempDataPath()
        {
            string suffix = eventId > 0 ? $"Event_{eventId}" : "Event_New";
            return Path.Combine(Path.GetTempPath(), $"GenioEventTemp_{suffix}.json");
        }

        public void SetIsLoadingFromSettings(bool value)
        {
            isLoadingFromSettings = value;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                LoadAllGroups();
                foreach (var participation in groupParticipations)
                {
                    UpdateParticipantCard(participation);
                }
                RefreshCuratorsList();
                UpdateResultFieldValidation();
            });
        }

        private void OnGroupResultTextChanged(object sender, TextChangedEventArgs e)
        {
            UpdateResultFieldValidation();
            UpdateSaveButtonState();
        }

        private void UpdateResultFieldValidation()
        {
            Dispatcher.Invoke(() =>
            {
                bool hasSelectedGroup = selectedGroupForResult != null;
                bool hasExistingResult = groupParticipations.Any(gp => gp.group_id == selectedGroupForResult?.group_id);
                bool resultIsEmpty = string.IsNullOrWhiteSpace(GroupResultTextBox.Text);
                bool needsValidation = hasSelectedGroup && !hasExistingResult && resultIsEmpty;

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
                        ResultValidationText.Text = "Заполните результат участия этой группы";
                        ResultValidationText.Visibility = Visibility.Visible;
                    }
                    else
                    {
                        ResultValidationText.Visibility = Visibility.Collapsed;
                    }
                }
            });
        }

        private void AddEditGroupEventPage_Loaded(object sender, RoutedEventArgs e)
        {
            tempDataPath = GetTempDataPath();

            LoadEventTypes();
            LoadSpecializationsAndCurators();
            LoadAllGroups();

            if (isLoadingFromSettings)
            {
                RestoreFormDataFromFile();
                isLoadingFromSettings = false;
                return;
            }

            groupParticipations.Clear();
            ParticipantResultsPanel.Children.Clear();
            SelectedCuratorsPanel.Children.Clear();
            selectedCurators.Clear();

            if (isEditMode && eventId > 0)
            {
                DeleteButton.IsEnabled = true;
                LoadEventData();
                LoadExistingParticipations();
            }
            else
            {
                DeleteButton.IsEnabled = false;
                EventDateTextBox.Text = DateTime.Today.ToString("dd.MM.yyyy");
                EventLevelComboBox.SelectedIndex = 0;
                if (EventTypeComboBox.Items.Count > 0)
                    EventTypeComboBox.SelectedIndex = 0;
            }

            GroupSearchTextBox.Text = "Поиск...";
            GroupSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
            GroupSearchTextBox.GotFocus += GroupSearchTextBox_GotFocus;
            GroupSearchTextBox.LostFocus += GroupSearchTextBox_LostFocus;
            GroupSearchTextBox.TextChanged += GroupSearchTextBox_TextChanged;

            UpdateSaveButtonState();
        }

        private void LoadEventTypes()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_EventTypes_GetAll().ToList();
                    eventTypes = result.Select(r => new EventType
                    {
                        event_type_id = r.event_type_id,
                        type_name = r.type_name
                    }).ToList();

                    EventTypeComboBox.Items.Clear();
                    foreach (var type in eventTypes)
                    {
                        EventTypeComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = type.type_name,
                            Tag = type.event_type_id
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки типов мероприятий: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadEventData()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    // ИСПРАВЛЕНО: используем процедуру usp_Events_GetByIdWithType
                    var result = context.usp_Events_GetByIdWithType(eventId).FirstOrDefault();

                    if (result != null)
                    {
                        EventDateTextBox.Text = result.event_date.ToString("dd.MM.yyyy");
                        EventNameTextBox.Text = result.event_name;
                        EventLocationTextBox.Text = result.event_location;
                        EventNominationsTextBox.Text = result.nominations;

                        if (!string.IsNullOrEmpty(result.event_level))
                        {
                            for (int i = 0; i < EventLevelComboBox.Items.Count; i++)
                            {
                                var item = EventLevelComboBox.Items[i] as ComboBoxItem;
                                if (item != null && item.Content.ToString() == result.event_level)
                                {
                                    EventLevelComboBox.SelectedIndex = i;
                                    break;
                                }
                            }
                        }

                        if (result.event_type_id > 0)
                        {
                            for (int i = 0; i < EventTypeComboBox.Items.Count; i++)
                            {
                                var item = EventTypeComboBox.Items[i] as ComboBoxItem;
                                if (item != null && item.Tag is int typeId && typeId == result.event_type_id)
                                {
                                    EventTypeComboBox.SelectedIndex = i;
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных мероприятия: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadSpecializationsAndCurators()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var specs = context.usp_Specializations_GetAll().ToList();
                    specializationsDict = specs.ToDictionary(s => s.specialization_id, s => s.spec_name);

                    var employees = context.usp_Employees_GetAll().ToList();
                    curatorsDict = employees.ToDictionary(e => e.employee_id, e => new Employee
                    {
                        employee_id = e.employee_id,
                        last_name = e.last_name,
                        first_name = e.first_name,
                        middle_name = e.middle_name,
                        phone = e.phone
                    });
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadAllGroups()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Groups_GetAll(false).ToList();
                    allGroups = result.Select(r => new Group
                    {
                        group_id = r.group_id,
                        group_name = r.group_name,
                        specialization_id = r.specialization_id,
                        curator_id = r.curator_id,
                        is_active = r.is_active,
                        start_year = r.start_year
                    }).OrderBy(g => g.group_name).ToList();
                }

                GroupsList.Children.Clear();
                foreach (var group in allGroups)
                {
                    CreateGroupItem(group);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadExistingParticipations()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_GroupEvents_GetByEventSimple(eventId);

                    foreach (var participation in result)
                    {
                        var group = allGroups.FirstOrDefault(g => g.group_id == participation.group_id);
                        if (group != null)
                        {
                            var groupEvent = new GroupEvent
                            {
                                participation_id = participation.participation_id,
                                group_id = participation.group_id,
                                event_id = participation.event_id,
                                result = participation.result,
                                Group = group
                            };
                            groupParticipations.Add(groupEvent);
                            CreateParticipantCard(groupEvent);
                            UpdateGroupItem(group, true);
                            AddCuratorFromGroup(group);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки участия групп: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void AddCuratorFromGroup(Group group)
        {
            if (group.curator_id.HasValue && group.curator_id.Value > 0 && curatorsDict.ContainsKey(group.curator_id.Value))
            {
                var curator = curatorsDict[group.curator_id.Value];
                if (!selectedCurators.Any(c => c.employee_id == curator.employee_id))
                {
                    selectedCurators.Add(curator);
                    RefreshCuratorsList();
                }
            }
        }

        private void RemoveCuratorFromGroup(Group group)
        {
            if (group.curator_id.HasValue && group.curator_id.Value > 0)
            {
                bool hasOtherGroup = groupParticipations
                    .Any(gp => gp.group_id != group.group_id && gp.Group != null && gp.Group.curator_id.HasValue && gp.Group.curator_id.Value == group.curator_id.Value);

                if (!hasOtherGroup)
                {
                    var curator = selectedCurators.FirstOrDefault(c => c.employee_id == group.curator_id.Value);
                    if (curator != null)
                    {
                        selectedCurators.Remove(curator);
                        RefreshCuratorsList();
                    }
                }
            }
        }

        private void RefreshCuratorsList()
        {
            Dispatcher.Invoke(() =>
            {
                SelectedCuratorsPanel.Children.Clear();

                foreach (var curator in selectedCurators)
                {
                    string fullName = curator.last_name + " " + curator.first_name;
                    if (!string.IsNullOrEmpty(curator.middle_name))
                        fullName += " " + curator.middle_name;

                    var border = new Border
                    {
                        Style = (Style)FindResource("ParticipantResultItemStyle"),
                        Margin = new Thickness(0, 0, 0, 5)
                    };

                    var textBlock = new TextBlock
                    {
                        Text = fullName,
                        Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                        FontSize = 12,
                        VerticalAlignment = VerticalAlignment.Center,
                        Margin = new Thickness(10, 5, 10, 5)
                    };

                    border.Child = textBlock;
                    SelectedCuratorsPanel.Children.Add(border);
                }
            });
        }

        private string GetSpecializationName(int specializationId)
        {
            return specializationsDict.ContainsKey(specializationId)
                ? specializationsDict[specializationId]
                : "Не указана";
        }

        private void CreateGroupItem(Group group)
        {
            bool isParticipant = groupParticipations.Any(gp => gp.group_id == group.group_id);

            var border = new Border();
            border.Style = isParticipant ? (Style)FindResource("SelectedStudentItemStyle") : (Style)FindResource("UnselectedStudentItemStyle");

            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            string specName = GetSpecializationName(group.specialization_id);
            var textBlock = new TextBlock
            {
                Text = group.group_name + " - " + specName,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 13,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(10, 0, 10, 0)
            };

            var button = new Button
            {
                Width = 27,
                Height = 27,
                Tag = group,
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
                image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                button.ToolTip = "Удалить из участников";
            }
            else
            {
                button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
                button.ToolTip = "Добавить к участникам";
            }

            button.Content = image;
            button.Click += GroupSelectionButton_Click;

            Grid.SetColumn(textBlock, 0);
            Grid.SetColumn(button, 1);
            grid.Children.Add(textBlock);
            grid.Children.Add(button);

            border.Child = grid;
            border.Tag = group;
            border.MouseLeftButtonDown += (s, e) => GroupItem_MouseLeftButtonDown(s, e, group);

            GroupsList.Children.Add(border);
        }

        private void GroupSelectionButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is Group group)
            {
                var participation = groupParticipations.FirstOrDefault(gp => gp.group_id == group.group_id);

                if (participation != null)
                {
                    groupParticipations.Remove(participation);
                    RemoveParticipantCard(group.group_id);
                    RemoveCuratorFromGroup(group);

                    if (selectedGroupForResult != null && selectedGroupForResult.group_id == group.group_id)
                    {
                        selectedGroupForResult = null;
                        GroupResultTextBox.Text = "";
                        GroupResultTextBox.IsEnabled = false;
                        AddResultButton.IsEnabled = false;
                        UpdateResultFieldValidation();
                    }
                    UpdateGroupItem(group, false);
                }
                else
                {
                    selectedGroupForResult = group;
                    GroupResultTextBox.IsEnabled = true;
                    GroupResultTextBox.Text = "";
                    AddResultButton.IsEnabled = true;
                    UpdateAllGroupItemsSelection();
                    UpdateResultFieldValidation();
                }

                e.Handled = true;
                UpdateSaveButtonState();
            }
        }

        private void GroupItem_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e, Group group)
        {
            var participation = groupParticipations.FirstOrDefault(gp => gp.group_id == group.group_id);

            if (participation != null)
            {
                GroupResultTextBox.Text = participation.result;
                GroupResultTextBox.IsEnabled = true;
                AddResultButton.IsEnabled = true;
                selectedGroupForResult = group;
                UpdateAllGroupItemsSelection();
            }
            else
            {
                selectedGroupForResult = group;
                GroupResultTextBox.IsEnabled = true;
                GroupResultTextBox.Text = "";
                AddResultButton.IsEnabled = true;
                UpdateAllGroupItemsSelection();
            }
            UpdateResultFieldValidation();
        }

        private void UpdateAllGroupItemsSelection()
        {
            foreach (var child in GroupsList.Children)
            {
                if (child is Border border && border.Child is Grid grid)
                {
                    var group = border.Tag as Group;
                    if (group != null)
                    {
                        bool isParticipant = groupParticipations.Any(gp => gp.group_id == group.group_id);
                        bool isSelected = selectedGroupForResult != null && selectedGroupForResult.group_id == group.group_id;

                        border.Style = (isParticipant || isSelected) ? (Style)FindResource("SelectedStudentItemStyle") : (Style)FindResource("UnselectedStudentItemStyle");

                        var button = FindButtonInGrid(grid);
                        if (button != null)
                        {
                            var image = button.Content as Image;
                            if (image != null)
                            {
                                if (isParticipant)
                                {
                                    button.Style = (Style)FindResource("DeleteListItemButtonStyle");
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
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

        private void UpdateGroupItem(Group group, bool isParticipant)
        {
            foreach (var child in GroupsList.Children)
            {
                if (child is Border border && border.Tag is Group grp && grp.group_id == group.group_id)
                {
                    border.Style = isParticipant ? (Style)FindResource("SelectedStudentItemStyle") : (Style)FindResource("UnselectedStudentItemStyle");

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
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png"));
                                    button.ToolTip = "Удалить из участников";
                                }
                                else
                                {
                                    button.Style = (Style)FindResource("StudentSelectionButtonStyle");
                                    image.Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/addIcon.png"));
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
            if (selectedGroupForResult == null || string.IsNullOrWhiteSpace(GroupResultTextBox.Text))
            {
                CustomMessageBox.Show("Выберите группу и введите результат", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            var existingParticipation = groupParticipations.FirstOrDefault(gp => gp.group_id == selectedGroupForResult.group_id);

            if (existingParticipation != null)
            {
                existingParticipation.result = GroupResultTextBox.Text;
                UpdateParticipantCard(existingParticipation);
            }
            else
            {
                var participation = new GroupEvent
                {
                    group_id = selectedGroupForResult.group_id,
                    event_id = eventId,
                    result = GroupResultTextBox.Text,
                    Group = selectedGroupForResult
                };
                groupParticipations.Add(participation);
                CreateParticipantCard(participation);
                UpdateGroupItem(selectedGroupForResult, true);
                AddCuratorFromGroup(selectedGroupForResult);
            }

            selectedGroupForResult = null;
            GroupResultTextBox.Text = "";
            GroupResultTextBox.IsEnabled = false;
            AddResultButton.IsEnabled = false;
            UpdateAllGroupItemsSelection();
            UpdateResultFieldValidation();
            UpdateSaveButtonState();
        }

        private void CreateParticipantCard(GroupEvent participation)
        {
            var border = new Border { Style = (Style)FindResource("ParticipantResultItemStyle") };
            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            var mainStackPanel = new StackPanel { Orientation = Orientation.Vertical };

            string resultText = string.IsNullOrEmpty(participation.result) ? "(результат не указан)" : participation.result;
            var resultTextBlock = new TextBlock
            {
                Text = resultText,
                Foreground = (SolidColorBrush)FindResource("LightTextColor"),
                FontSize = 14,
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(0, 0, 0, 2)
            };

            string groupInfo = participation.Group.group_name;
            if (participation.Group != null)
            {
                string specName = GetSpecializationName(participation.Group.specialization_id);
                groupInfo += " - " + specName;
            }

            var groupTextBlock = new TextBlock
            {
                Text = groupInfo,
                Foreground = new SolidColorBrush(Color.FromArgb(255, 155, 155, 255)),
                FontSize = 12,
                FontStyle = FontStyles.Italic
            };

            mainStackPanel.Children.Add(resultTextBlock);
            mainStackPanel.Children.Add(groupTextBlock);

            var deleteButton = new Button
            {
                Style = (Style)FindResource("DeleteButtonStyle"),
                Tag = participation.group_id,
                Margin = new Thickness(10, 0, 0, 0),
                ToolTip = "Удалить результат"
            };

            var deleteImage = new Image
            {
                Source = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/Images/iconRemove.png")),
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
            border.Tag = participation.group_id;
            ParticipantResultsPanel.Children.Add(border);
        }

        private void UpdateParticipantCard(GroupEvent participation)
        {
            foreach (var child in ParticipantResultsPanel.Children)
            {
                if (child is Border border && border.Tag is int groupId && groupId == participation.group_id)
                {
                    if (border.Child is Grid grid && grid.Children[0] is StackPanel stackPanel && stackPanel.Children.Count > 0)
                    {
                        var resultTextBlock = stackPanel.Children[0] as TextBlock;
                        if (resultTextBlock != null)
                            resultTextBlock.Text = string.IsNullOrEmpty(participation.result) ? "(результат не указан)" : participation.result;
                    }
                    break;
                }
            }
        }

        private void RemoveParticipantCard(int groupId)
        {
            for (int i = 0; i < ParticipantResultsPanel.Children.Count; i++)
            {
                if (ParticipantResultsPanel.Children[i] is Border border && border.Tag is int id && id == groupId)
                {
                    ParticipantResultsPanel.Children.RemoveAt(i);
                    break;
                }
            }
        }

        private void DeleteParticipantButton_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button != null && button.Tag is int groupId)
            {
                var participation = groupParticipations.FirstOrDefault(gp => gp.group_id == groupId);
                if (participation != null)
                {
                    groupParticipations.Remove(participation);
                    RemoveCuratorFromGroup(participation.Group);
                }

                RemoveParticipantCard(groupId);

                var group = allGroups.FirstOrDefault(g => g.group_id == groupId);
                if (group != null)
                    UpdateGroupItem(group, false);

                if (selectedGroupForResult != null && selectedGroupForResult.group_id == groupId)
                {
                    selectedGroupForResult = null;
                    GroupResultTextBox.Text = "";
                    GroupResultTextBox.IsEnabled = false;
                    AddResultButton.IsEnabled = false;
                    UpdateResultFieldValidation();
                }
                UpdateSaveButtonState();
            }
        }

        private void FilterGroups(string searchText)
        {
            if (string.IsNullOrWhiteSpace(searchText) || searchText == "Поиск...")
            {
                GroupsList.Children.Clear();
                foreach (var group in allGroups)
                {
                    CreateGroupItem(group);
                }
                return;
            }

            GroupsList.Children.Clear();

            var filteredGroups = allGroups.Where(g =>
                g.group_name.ToLower().Contains(searchText.ToLower()) ||
                GetSpecializationName(g.specialization_id).ToLower().Contains(searchText.ToLower())
            ).ToList();

            foreach (var group in filteredGroups)
            {
                CreateGroupItem(group);
            }

            if (filteredGroups.Count == 0)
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
                GroupsList.Children.Add(messageBorder);
            }
        }

        private void GroupSearchTextBox_GotFocus(object sender, RoutedEventArgs e)
        {
            if (GroupSearchTextBox.Text == "Поиск...")
            {
                GroupSearchTextBox.Text = "";
            }
        }

        private void GroupSearchTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(GroupSearchTextBox.Text))
            {
                GroupSearchTextBox.Text = "Поиск...";
                GroupSearchTextBox.Foreground = new SolidColorBrush(Color.FromArgb(255, 140, 140, 140));
                LoadAllGroups();
            }
        }

        private void GroupSearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(GroupSearchTextBox.Text) && GroupSearchTextBox.Text != "Поиск...")
            {
                FilterGroups(GroupSearchTextBox.Text);
            }
            else if (string.IsNullOrWhiteSpace(GroupSearchTextBox.Text))
            {
                LoadAllGroups();
            }
        }

        private void AddGroupButton_Click(object sender, RoutedEventArgs e)
        {
            SaveFormDataToFile();
            SaveCuratorsToFile();

            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
            {
                mainWindow.NavigateToSettingsWithReturn("AddEditGroupEventPage", eventId, 0, false);
            }
        }

        private void SaveFormDataToFile()
        {
            try
            {
                var savedData = new SavedEventData
                {
                    EventName = EventNameTextBox.Text,
                    EventDate = EventDateTextBox.Text,
                    EventLocation = EventLocationTextBox.Text,
                    EventNominations = EventNominationsTextBox.Text,
                    EventLevel = EventLevelComboBox.SelectedItem is ComboBoxItem levelItem ? levelItem.Content.ToString() : null,
                    EventTypeId = EventTypeComboBox.SelectedItem is ComboBoxItem typeItem && typeItem.Tag is int typeId ? typeId : (int?)null
                };

                foreach (var p in groupParticipations)
                {
                    savedData.Participations.Add(new SavedParticipation
                    {
                        GroupId = p.group_id,
                        Result = p.result,
                        GroupName = p.Group?.group_name ?? "",
                        SpecializationId = p.Group?.specialization_id,
                        CuratorId = p.Group?.curator_id
                    });
                }

                foreach (var curator in selectedCurators)
                {
                    savedData.SelectedCurators.Add(new SavedCurator
                    {
                        EmployeeId = curator.employee_id,
                        LastName = curator.last_name,
                        FirstName = curator.first_name,
                        MiddleName = curator.middle_name,
                        Phone = curator.phone
                    });
                }

                string directory = Path.GetDirectoryName(tempDataPath);
                if (!Directory.Exists(directory))
                    Directory.CreateDirectory(directory);

                File.WriteAllText(tempDataPath, JsonConvert.SerializeObject(savedData, Formatting.Indented));
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void SaveCuratorsToFile()
        {
            try
            {
                string curatorsPath = tempDataPath + ".curators";
                var curatorData = new List<SavedCurator>();
                foreach (var curator in selectedCurators)
                {
                    curatorData.Add(new SavedCurator
                    {
                        EmployeeId = curator.employee_id,
                        LastName = curator.last_name,
                        FirstName = curator.first_name,
                        MiddleName = curator.middle_name,
                        Phone = curator.phone
                    });
                }
                File.WriteAllText(curatorsPath, JsonConvert.SerializeObject(curatorData, Formatting.Indented));
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Ошибка сохранения кураторов: " + ex.Message);
            }
        }

        private void LoadCuratorsFromFile()
        {
            try
            {
                string curatorsPath = tempDataPath + ".curators";
                if (!File.Exists(curatorsPath)) return;

                string json = File.ReadAllText(curatorsPath);
                var savedCurators = JsonConvert.DeserializeObject<List<SavedCurator>>(json);

                if (savedCurators != null)
                {
                    selectedCurators.Clear();
                    foreach (var saved in savedCurators)
                    {
                        Employee curator = null;
                        if (curatorsDict.ContainsKey(saved.EmployeeId))
                        {
                            curator = curatorsDict[saved.EmployeeId];
                        }
                        else
                        {
                            curator = new Employee
                            {
                                employee_id = saved.EmployeeId,
                                last_name = saved.LastName,
                                first_name = saved.FirstName,
                                middle_name = saved.MiddleName,
                                phone = saved.Phone
                            };
                        }
                        selectedCurators.Add(curator);
                    }
                    RefreshCuratorsList();
                }

                if (File.Exists(curatorsPath))
                    File.Delete(curatorsPath);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Ошибка загрузки кураторов: " + ex.Message);
            }
        }

        public void RestoreFormDataFromFile()
        {
            try
            {
                if (!File.Exists(tempDataPath))
                    return;

                string json = File.ReadAllText(tempDataPath);
                var savedData = JsonConvert.DeserializeObject<SavedEventData>(json);

                if (savedData == null)
                    return;

                EventNameTextBox.Text = savedData.EventName ?? "";
                EventDateTextBox.Text = savedData.EventDate ?? "";
                EventLocationTextBox.Text = savedData.EventLocation ?? "";
                EventNominationsTextBox.Text = savedData.EventNominations ?? "";

                if (!string.IsNullOrEmpty(savedData.EventLevel))
                {
                    for (int i = 0; i < EventLevelComboBox.Items.Count; i++)
                    {
                        var item = EventLevelComboBox.Items[i] as ComboBoxItem;
                        if (item != null && item.Content.ToString() == savedData.EventLevel)
                        {
                            EventLevelComboBox.SelectedIndex = i;
                            break;
                        }
                    }
                }

                if (savedData.EventTypeId.HasValue)
                {
                    for (int i = 0; i < EventTypeComboBox.Items.Count; i++)
                    {
                        var item = EventTypeComboBox.Items[i] as ComboBoxItem;
                        if (item != null && item.Tag is int id && id == savedData.EventTypeId.Value)
                        {
                            EventTypeComboBox.SelectedIndex = i;
                            break;
                        }
                    }
                }

                groupParticipations.Clear();
                ParticipantResultsPanel.Children.Clear();
                selectedCurators.Clear();

                foreach (var temp in savedData.Participations)
                {
                    var group = allGroups.FirstOrDefault(g => g.group_id == temp.GroupId);

                    if (group == null && !string.IsNullOrEmpty(temp.GroupName))
                    {
                        group = new Group
                        {
                            group_id = temp.GroupId,
                            group_name = temp.GroupName,
                            specialization_id = temp.SpecializationId ?? 0,
                            curator_id = temp.CuratorId
                        };
                        if (!allGroups.Any(g => g.group_id == temp.GroupId))
                        {
                            allGroups.Add(group);
                        }
                    }

                    if (group != null)
                    {
                        var groupEvent = new GroupEvent
                        {
                            group_id = temp.GroupId,
                            event_id = eventId,
                            result = temp.Result,
                            Group = group
                        };
                        groupParticipations.Add(groupEvent);
                        CreateParticipantCard(groupEvent);
                        UpdateGroupItem(group, true);
                    }
                }

                LoadCuratorsFromFile();

                if (selectedCurators.Count == 0)
                {
                    foreach (var savedCurator in savedData.SelectedCurators)
                    {
                        if (!selectedCurators.Any(c => c.employee_id == savedCurator.EmployeeId))
                        {
                            var curator = new Employee
                            {
                                employee_id = savedCurator.EmployeeId,
                                last_name = savedCurator.LastName,
                                first_name = savedCurator.FirstName,
                                middle_name = savedCurator.MiddleName,
                                phone = savedCurator.Phone
                            };
                            selectedCurators.Add(curator);
                        }
                    }
                }

                RefreshCuratorsList();
                UpdateSaveButtonState();
                UpdateResultFieldValidation();

                Dispatcher.BeginInvoke(new Action(() =>
                {
                    UpdateAllGroupItemsSelection();
                    GroupsList.Children.Clear();
                    foreach (var group in allGroups)
                    {
                        CreateGroupItem(group);
                    }
                }));

                if (File.Exists(tempDataPath))
                    File.Delete(tempDataPath);
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка восстановления данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void BackButton_Click(object sender, RoutedEventArgs e)
        {
            if (File.Exists(tempDataPath))
                File.Delete(tempDataPath);

            string curatorsPath = tempDataPath + ".curators";
            if (File.Exists(curatorsPath))
                File.Delete(curatorsPath);

            var mainWindow = Window.GetWindow(this) as MainWindow;
            if (mainWindow != null)
                mainWindow.LoadPage("GroupEvents");
        }

        private void UpdateSaveButtonState()
        {
            if (SaveButton != null)
            {
                bool hasGroups = groupParticipations.Any();
                bool hasEventName = !string.IsNullOrWhiteSpace(EventNameTextBox.Text);
                SaveButton.IsEnabled = hasGroups && hasEventName;
            }
        }

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(EventNameTextBox.Text))
            {
                CustomMessageBox.Show("Введите название мероприятия", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(EventDateTextBox.Text))
            {
                CustomMessageBox.Show("Выберите дату мероприятия", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (EventTypeComboBox.SelectedItem == null)
            {
                CustomMessageBox.Show("Выберите тип мероприятия", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            if (!groupParticipations.Any())
            {
                CustomMessageBox.Show("Добавьте хотя бы одну группу-участника", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    int? eventTypeId = null;
                    if (EventTypeComboBox.SelectedItem is ComboBoxItem typeItem && typeItem.Tag is int typeId)
                        eventTypeId = typeId;

                    string eventLevel = "";
                    if (EventLevelComboBox.SelectedItem is ComboBoxItem levelItem)
                        eventLevel = levelItem.Content.ToString();

                    DateTime eventDate = DateTime.ParseExact(EventDateTextBox.Text, "dd.MM.yyyy", null);

                    if (isEditMode && eventId > 0)
                    {
                        context.usp_Events_Update(
                            eventId,
                            EventNameTextBox.Text.Trim(),
                            eventDate,
                            eventTypeId,
                            eventLevel,
                            EventLocationTextBox.Text.Trim(),
                            EventNominationsTextBox.Text.Trim(),
                            true
                        );

                        var oldParticipations = context.GroupEvents.Where(ge => ge.event_id == eventId).ToList();
                        foreach (var old in oldParticipations)
                        {
                            context.GroupEvents.Remove(old);
                        }
                    }
                    else
                    {
                        var eventIdParam = new System.Data.Entity.Core.Objects.ObjectParameter("event_id", typeof(int));
                        context.usp_Events_Insert(
                            EventNameTextBox.Text.Trim(),
                            eventDate,
                            eventTypeId,
                            eventLevel,
                            EventLocationTextBox.Text.Trim(),
                            EventNominationsTextBox.Text.Trim(),
                            true,
                            eventIdParam
                        );
                        eventId = (int)eventIdParam.Value;
                    }

                    foreach (var participation in groupParticipations)
                    {
                        var newParticipation = new GroupEvent
                        {
                            group_id = participation.group_id,
                            event_id = eventId,
                            result = participation.result
                        };
                        context.GroupEvents.Add(newParticipation);
                    }

                    context.SaveChanges();
                }

                if (File.Exists(tempDataPath))
                    File.Delete(tempDataPath);

                string curatorsPath = tempDataPath + ".curators";
                if (File.Exists(curatorsPath))
                    File.Delete(curatorsPath);

                CustomMessageBox.Show(
                    isEditMode ? "Изменения сохранены" : "Мероприятие успешно добавлено",
                    isEditMode ? "Сохранение" : "Добавление",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

                var mainWindow = Window.GetWindow(this) as MainWindow;
                if (mainWindow != null)
                    mainWindow.LoadPage("GroupEvents");
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка сохранения данных: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void DeleteButton_Click(object sender, RoutedEventArgs e)
        {
            if (isEditMode && eventId > 0)
            {
                var result = CustomMessageBox.Show("Вы уверены, что хотите удалить это групповое мероприятие?\nВсе данные об участии групп будут также удалены.",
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

                        if (File.Exists(tempDataPath))
                            File.Delete(tempDataPath);

                        string curatorsPath = tempDataPath + ".curators";
                        if (File.Exists(curatorsPath))
                            File.Delete(curatorsPath);

                        CustomMessageBox.Show("Групповое мероприятие удалено", "Удаление",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

                        var mainWindow = Window.GetWindow(this) as MainWindow;
                        if (mainWindow != null)
                            mainWindow.LoadPage("GroupEvents");
                    }
                    catch (Exception ex)
                    {
                        CustomMessageBox.Show("Ошибка удаления: " + ex.Message, "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    }
                }
            }
        }
        private void EventDateButton_Click(object sender, RoutedEventArgs e)
        {
            DatePickerPopup.PlacementTarget = EventDateButton;
            DatePickerPopup.IsOpen = true;
            DatePickerCalendar.DisplayDate = DateTime.Today;
            if (!string.IsNullOrEmpty(EventDateTextBox.Text))
            {
                DateTime currentDate;
                if (DateTime.TryParseExact(EventDateTextBox.Text, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out currentDate))
                {
                    DatePickerCalendar.SelectedDate = currentDate;
                }
            }
        }

        private void DatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DatePickerCalendar.SelectedDate.HasValue)
            {
                EventDateTextBox.Text = DatePickerCalendar.SelectedDate.Value.ToString("dd.MM.yyyy");
                DatePickerPopup.IsOpen = false;
            }
        }
    }
}