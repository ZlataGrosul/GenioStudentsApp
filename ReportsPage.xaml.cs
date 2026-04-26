using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Word = Microsoft.Office.Interop.Word;

namespace GenioStudentsApp
{
    public partial class ReportsPage : Page
    {
        // Статические свойства для передачи ID между страницами
        public static int? SelectedStudentId { get; set; }
        public static int? SelectedGroupId { get; set; }

        // Цвета для таблицы (лавандово-светлый)
        private static readonly SolidColorBrush HeaderBackground = new SolidColorBrush(Color.FromRgb(230, 230, 250));
        private static readonly SolidColorBrush RowBackground = new SolidColorBrush(Color.FromRgb(245, 245, 255));
        private static readonly SolidColorBrush AlternatingRowBackground = new SolidColorBrush(Color.FromRgb(255, 255, 255));

        private List<string> selectedSpecialties = new List<string>();
        private List<int> selectedCourses = new List<int>();
        private DateTime startDate = new DateTime(2024, 9, 1);
        private DateTime endDate = DateTime.Now;
        private bool isReportGenerated = false;
        private TextBox currentDateTextBox = null;
        private Dictionary<CheckBox, string> specialtyCheckBoxes = new Dictionary<CheckBox, string>();
        private string currentReportType = "Olympiad";
        private int? selectedStudentId = null;
        private int? selectedGroupId = null;
        private List<Student> allStudents = new List<Student>();
        private List<Group> allGroups = new List<Group>();
        private List<EventType> eventTypes = new List<EventType>();

        // Данные для отчета (сохраняем после загрузки)
        private List<StudentEvent> currentParticipations = new List<StudentEvent>();
        private StudentReportData currentStudentData = null;
        private GroupReportData currentGroupData = null;

        private bool _pendingReportTypeSet = false;
        private bool _isPageLoaded = false;

        private string TemplatesPath
        {
            get
            {
                return Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location), "Templates");
            }
        }

        public ReportsPage()
        {
            InitializeComponent();
            DatePickerCalendar.SelectedDatesChanged += DatePickerCalendar_SelectedDatesChanged;
            UpdateDateTexts();
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        public ReportsPage(string reportType) : this()
        {
            currentReportType = reportType;
            _pendingReportTypeSet = true;

            if (reportType == "Student" && SelectedStudentId.HasValue && SelectedStudentId.Value > 0)
            {
                selectedStudentId = SelectedStudentId.Value;
            }
            else if (reportType == "Group" && SelectedGroupId.HasValue && SelectedGroupId.Value > 0)
            {
                selectedGroupId = SelectedGroupId.Value;
            }

            SelectedStudentId = null;
            SelectedGroupId = null;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                if (isReportGenerated)
                {
                    DisplayReportInFlowDocument();
                }
            });
        }

        private void Page_Loaded(object sender, RoutedEventArgs e)
        {
            LoadSpecialtiesFromDatabase();
            LoadEventTypesFromDatabase();
            LoadStudentsFromDatabase();
            LoadGroupsFromDatabase();
            LoadDefaultSelections();

            if (selectedStudentId.HasValue && selectedStudentId.Value > 0)
            {
                SetSelectedStudent(selectedStudentId.Value);
            }

            if (selectedGroupId.HasValue && selectedGroupId.Value > 0)
            {
                SetSelectedGroup(selectedGroupId.Value);
            }

            if (_pendingReportTypeSet && !string.IsNullOrEmpty(currentReportType))
            {
                SetReportType(currentReportType);
                _pendingReportTypeSet = false;
            }

            _isPageLoaded = true;
            UpdateExportButtonsState();
        }

        private void SetSelectedStudent(int studentId)
        {
            foreach (var item in StudentComboBox.Items)
            {
                var comboItem = item as ComboBoxItem;
                if (comboItem != null && (int)comboItem.Tag == studentId)
                {
                    StudentComboBox.SelectedItem = comboItem;
                    break;
                }
            }
        }

        private void SetSelectedGroup(int groupId)
        {
            foreach (var item in GroupComboBox.Items)
            {
                var comboItem = item as ComboBoxItem;
                if (comboItem != null && (int)comboItem.Tag == groupId)
                {
                    GroupComboBox.SelectedItem = comboItem;
                    break;
                }
            }
        }

        private void SetReportType(string reportType)
        {
            currentReportType = reportType;

            if (ReportTypeComboBox.Items.Count == 0) return;

            foreach (var item in ReportTypeComboBox.Items)
            {
                var comboItem = item as ComboBoxItem;
                if (comboItem != null && comboItem.Tag?.ToString() == reportType)
                {
                    ReportTypeComboBox.SelectedItem = comboItem;
                    break;
                }
            }
            UpdateFilterVisibility();
        }

        private void UpdateFilterVisibility()
        {
            switch (currentReportType)
            {
                case "Olympiad":
                    StudentFilterBorder.Visibility = Visibility.Collapsed;
                    GroupFilterBorder.Visibility = Visibility.Collapsed;
                    OlympiadFiltersGrid.Visibility = Visibility.Visible;
                    break;
                case "Student":
                    StudentFilterBorder.Visibility = Visibility.Visible;
                    GroupFilterBorder.Visibility = Visibility.Collapsed;
                    OlympiadFiltersGrid.Visibility = Visibility.Collapsed;
                    break;
                case "Group":
                    StudentFilterBorder.Visibility = Visibility.Collapsed;
                    GroupFilterBorder.Visibility = Visibility.Visible;
                    OlympiadFiltersGrid.Visibility = Visibility.Collapsed;
                    break;
            }
        }

        private void LoadStudentsFromDatabase()
        {
            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    var result = db.usp_Students_GetAll();
                    allStudents = result.Select(r => new Student
                    {
                        student_id = r.student_id,
                        last_name = r.last_name,
                        first_name = r.first_name,
                        middle_name = r.middle_name,
                        course_number = r.course_number,
                        group_id = r.group_id
                    }).OrderBy(s => s.last_name).ThenBy(s => s.first_name).ToList();

                    StudentComboBox.Items.Clear();
                    StudentComboBox.Items.Add(new ComboBoxItem { Content = "Выберите учащегося", Tag = 0 });
                    foreach (var student in allStudents)
                    {
                        string fullName = $"{student.last_name} {student.first_name} {student.middle_name}".Trim();
                        StudentComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = fullName,
                            Tag = student.student_id
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки студентов: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }
        private void LoadGroupsFromDatabase()
        {
            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    var result = db.usp_Groups_GetAll(false);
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

                    GroupComboBox.Items.Clear();
                    GroupComboBox.Items.Add(new ComboBoxItem { Content = "Выберите группу", Tag = 0 });
                    foreach (var group in allGroups)
                    {
                        GroupComboBox.Items.Add(new ComboBoxItem
                        {
                            Content = group.group_name,
                            Tag = group.group_id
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
        private void LoadEventTypesFromDatabase()
        {
            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    var result = db.usp_EventTypes_GetAll();
                    eventTypes = result.Select(r => new EventType
                    {
                        event_type_id = r.event_type_id,
                        type_name = r.type_name
                    }).ToList();
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки типов мероприятий: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadSpecialtiesFromDatabase()
        {
            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    var result = db.usp_Specializations_GetAll();
                    var specialties = result.Select(r => r.spec_name).OrderBy(n => n).ToList();

                    SpecialtiesPanel.Children.Clear();
                    specialtyCheckBoxes.Clear();
                    foreach (var specialty in specialties)
                    {
                        var checkBox = new CheckBox
                        {
                            Content = specialty,
                            Margin = new Thickness(0, 0, 0, 6),
                            Style = (Style)FindResource("ReportCheckBoxStyle"),
                            FontSize = 12
                        };
                        checkBox.Checked += SpecialtyCheckBox_Changed;
                        checkBox.Unchecked += SpecialtyCheckBox_Changed;
                        specialtyCheckBoxes.Add(checkBox, specialty);
                        SpecialtiesPanel.Children.Add(checkBox);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка загрузки специальностей: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadDefaultSelections()
        {
            foreach (var checkBox in specialtyCheckBoxes.Keys)
            {
                checkBox.IsChecked = true;
            }
            UpdateSelectedSpecialties();
            if (Course1 != null) Course1.IsChecked = true;
            if (Course2 != null) Course2.IsChecked = true;
            if (Course3 != null) Course3.IsChecked = true;
            if (Course4 != null) Course4.IsChecked = true;
            UpdateSelectedCourses();
        }

        private void UpdateDateTexts()
        {
            DateFromText.Text = startDate.ToString("dd.MM.yyyy");
            DateToText.Text = endDate.ToString("dd.MM.yyyy");
        }

        private void UpdateExportButtonsState()
        {
            ExportWordBtn.IsEnabled = isReportGenerated;
            if (isReportGenerated)
            {
                ExportWordBtn.Style = (Style)FindResource("AccentButtonStyle");
            }
            else
            {
                ExportWordBtn.Style = (Style)FindResource("DisabledButtonStyle");
            }
        }

        private void ReportTypeComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!_isPageLoaded) return;

            var selectedItem = ReportTypeComboBox.SelectedItem as ComboBoxItem;
            if (selectedItem != null && selectedItem.Tag != null)
            {
                currentReportType = selectedItem.Tag.ToString();
                UpdateFilterVisibility();
                isReportGenerated = false;
                UpdateExportButtonsState();
                if (ReportDocument != null)
                    ReportDocument.Blocks.Clear();
            }
        }

        private void GenerateBtn_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (currentReportType == "Student")
                {
                    var selectedStudent = StudentComboBox.SelectedItem as ComboBoxItem;
                    if (selectedStudent == null || (int)selectedStudent.Tag == 0)
                    {
                        CustomMessageBox.Show("Выберите учащегося для отчета", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }
                    selectedStudentId = (int)selectedStudent.Tag;
                }
                else if (currentReportType == "Group")
                {
                    var selectedGroup = GroupComboBox.SelectedItem as ComboBoxItem;
                    if (selectedGroup == null || (int)selectedGroup.Tag == 0)
                    {
                        CustomMessageBox.Show("Выберите группу для отчета", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                        return;
                    }
                    selectedGroupId = (int)selectedGroup.Tag;
                }
                else
                {
                    UpdateSelectedSpecialties();
                    UpdateSelectedCourses();
                }

                LoadReportData();
                DisplayReportInFlowDocument();
                isReportGenerated = true;
                UpdateExportButtonsState();
                CustomMessageBox.Show("Отчет успешно сформирован!", "Успех",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void LoadReportData()
        {
            using (var db = new GenioStudentsEntities())
            {
                switch (currentReportType)
                {
                    case "Olympiad":
                        currentParticipations = GetFilteredOlympiadParticipations(db);
                        break;
                    case "Student":
                        if (selectedStudentId.HasValue && selectedStudentId.Value > 0)
                        {
                            currentStudentData = GetStudentReportData(db, selectedStudentId.Value);
                        }
                        else
                        {
                            var selectedStudent = StudentComboBox.SelectedItem as ComboBoxItem;
                            if (selectedStudent != null && (int)selectedStudent.Tag > 0)
                            {
                                currentStudentData = GetStudentReportData(db, (int)selectedStudent.Tag);
                                selectedStudentId = (int)selectedStudent.Tag;
                            }
                        }
                        break;
                    case "Group":
                        if (selectedGroupId.HasValue && selectedGroupId.Value > 0)
                        {
                            currentGroupData = GetGroupReportData(db, selectedGroupId.Value);
                        }
                        else
                        {
                            var selectedGroup = GroupComboBox.SelectedItem as ComboBoxItem;
                            if (selectedGroup != null && (int)selectedGroup.Tag > 0)
                            {
                                currentGroupData = GetGroupReportData(db, (int)selectedGroup.Tag);
                                selectedGroupId = (int)selectedGroup.Tag;
                            }
                        }
                        break;
                }
            }
        }

        private List<StudentEvent> GetFilteredOlympiadParticipations(GenioStudentsEntities db)
        {
            var participations = db.StudentEvents
                .Where(se => se.Event.event_date >= startDate && se.Event.event_date <= endDate)
                .ToList();

            if (selectedCourses.Any())
            {
                var studentIds = db.Students
                    .Where(s => selectedCourses.Contains(s.course_number))
                    .Select(s => s.student_id)
                    .ToList();
                participations = participations.Where(se => studentIds.Contains(se.student_id)).ToList();
            }

            if (selectedSpecialties.Any())
            {
                var groupIds = db.Groups
                    .Where(g => selectedSpecialties.Contains(g.Specialization.spec_name))
                    .Select(g => g.group_id)
                    .ToList();
                var studentIds = db.Students
                    .Where(s => groupIds.Contains(s.group_id))
                    .Select(s => s.student_id)
                    .ToList();
                participations = participations.Where(se => studentIds.Contains(se.student_id)).ToList();
            }

            // Загружаем связанные данные в память
            foreach (var p in participations)
            {
                if (p.Student != null)
                {
                    var studentName = p.Student.last_name + " " + p.Student.first_name;
                }
                if (p.Event != null)
                {
                    var eventName = p.Event.event_name;
                }
            }

            return participations.OrderByDescending(se => se.Event.event_date).ToList();
        }

        private StudentReportData GetStudentReportData(GenioStudentsEntities db, int studentId)
        {
            var studentResult = db.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();
            Student student = null;
            string groupName = "";
            if (studentResult != null)
            {
                groupName = studentResult.group_name;
                student = new Student
                {
                    student_id = studentResult.student_id,
                    last_name = studentResult.last_name,
                    first_name = studentResult.first_name,
                    middle_name = studentResult.middle_name,
                    course_number = studentResult.course_number,
                    group_id = studentResult.group_id,
                    Group = new Group { group_name = studentResult.group_name }
                };
            }

            var eventsQuery = from se in db.StudentEvents
                              join e in db.Events on se.event_id equals e.event_id
                              where se.student_id == studentId && e.event_date >= startDate && e.event_date <= endDate && e.is_group_event == false
                              select new
                              {
                                  se.student_id,
                                  se.event_id,
                                  se.result,
                                  Event = new
                                  {
                                      e.event_id,
                                      e.event_name,
                                      e.event_date,
                                      e.event_level,
                                      e.event_location
                                  }
                              };

            var events = eventsQuery.ToList().Select(r => new StudentEvent
            {
                student_id = r.student_id,
                event_id = r.event_id,
                result = r.result,
                Event = new Event
                {
                    event_id = r.Event.event_id,
                    event_name = r.Event.event_name,
                    event_date = r.Event.event_date,
                    event_level = r.Event.event_level,
                    event_location = r.Event.event_location
                }
            }).OrderByDescending(se => se.Event.event_date).ToList();

            var honorBoardQuery = db.HonorBoards
                .Where(h => h.student_id == studentId && h.placement_date >= startDate && h.placement_date <= endDate)
                .Select(h => new
                {
                    h.honor_id,
                    h.student_id,
                    h.placement_date
                })
                .OrderByDescending(h => h.placement_date);

            var honorBoardEntries = honorBoardQuery.ToList().Select(h => new HonorBoard
            {
                honor_id = h.honor_id,
                student_id = h.student_id,
                placement_date = h.placement_date
            }).ToList();

            return new StudentReportData
            {
                Student = student,
                Events = events,
                HonorBoardEntries = honorBoardEntries,
                GroupName = groupName
            };
        }

        private GroupReportData GetGroupReportData(GenioStudentsEntities db, int groupId)
        {
            var groupResult = db.usp_Groups_GetById(groupId).FirstOrDefault();
            Group group = null;
            if (groupResult != null)
            {
                group = new Group
                {
                    group_id = groupResult.group_id,
                    group_name = groupResult.group_name,
                    specialization_id = groupResult.specialization_id
                };
            }

            var students = db.Students.Where(s => s.group_id == groupId).ToList();
            var studentIds = students.Select(s => s.student_id).ToList();

            var participationsQuery = from se in db.StudentEvents
                                      join e in db.Events on se.event_id equals e.event_id
                                      where studentIds.Contains(se.student_id) && e.event_date >= startDate && e.event_date <= endDate && e.is_group_event == false
                                      select new
                                      {
                                          se.student_id,
                                          se.event_id,
                                          se.result,
                                          Event = new
                                          {
                                              e.event_id,
                                              e.event_name,
                                              e.event_date,
                                              e.event_level,
                                              e.event_location
                                          }
                                      };

            var participations = participationsQuery.ToList().Select(r => new StudentEvent
            {
                student_id = r.student_id,
                event_id = r.event_id,
                result = r.result,
                Event = new Event
                {
                    event_id = r.Event.event_id,
                    event_name = r.Event.event_name,
                    event_date = r.Event.event_date,
                    event_level = r.Event.event_level,
                    event_location = r.Event.event_location
                },
                Student = students.FirstOrDefault(s => s.student_id == r.student_id)
            }).OrderByDescending(p => p.Event.event_date).ToList();

            var honorBoardEntries = (from h in db.HonorBoards
                                     where studentIds.Contains(h.student_id) && h.placement_date >= startDate && h.placement_date <= endDate
                                     select new
                                     {
                                         h.honor_id,
                                         h.student_id,
                                         h.placement_date
                                     }).ToList()
                                     .Select(h => new HonorBoard
                                     {
                                         honor_id = h.honor_id,
                                         student_id = h.student_id,
                                         placement_date = h.placement_date,
                                         Student = students.FirstOrDefault(s => s.student_id == h.student_id)
                                     })
                                     .OrderByDescending(h => h.placement_date)
                                     .ToList();

            return new GroupReportData
            {
                Group = group,
                Students = students,
                Participations = participations,
                HonorBoardEntries = honorBoardEntries
            };
        }

        private void DisplayReportInFlowDocument()
        {
            if (ReportDocument == null) return;
            ReportDocument.Blocks.Clear();

            var headerParagraph = new Paragraph
            {
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 5)
            };
            headerParagraph.Inlines.Add(new Run("Частное учреждение образования") { FontSize = 12 });
            headerParagraph.Inlines.Add(new LineBreak());
            headerParagraph.Inlines.Add(new Run("«Колледж бизнеса и права»") { FontSize = 12, FontWeight = FontWeights.Bold });
            ReportDocument.Blocks.Add(headerParagraph);

            ReportDocument.Blocks.Add(new Paragraph { Margin = new Thickness(0, 0, 0, 10) });

            var title = new Paragraph
            {
                FontSize = 16,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 5)
            };
            title.Inlines.Add(new Run("Отчет"));
            ReportDocument.Blocks.Add(title);

            var subtitle = new Paragraph
            {
                FontSize = 14,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 10)
            };
            string subtitleText = GetReportTitle();
            subtitle.Inlines.Add(new Run(subtitleText));
            ReportDocument.Blocks.Add(subtitle);

            var periodInfo = new Paragraph
            {
                FontSize = 12,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 5)
            };
            periodInfo.Inlines.Add(new Run($"Период: {startDate:dd.MM.yyyy} - {endDate:dd.MM.yyyy}"));
            ReportDocument.Blocks.Add(periodInfo);

            var dateGenerated = new Paragraph
            {
                FontSize = 11,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 20),
                FontStyle = FontStyles.Italic
            };
            dateGenerated.Inlines.Add(new Run($"{DateTime.Now:dd.MM.yyyy HH:mm}"));
            ReportDocument.Blocks.Add(dateGenerated);

            try
            {
                switch (currentReportType)
                {
                    case "Olympiad":
                        DisplayOlympiadTableInFlowDocument(currentParticipations);
                        break;
                    case "Student":
                        if (currentStudentData != null)
                            DisplayStudentReportInFlowDocument(currentStudentData);
                        break;
                    case "Group":
                        if (currentGroupData != null)
                            DisplayGroupReportInFlowDocument(currentGroupData);
                        break;
                }
            }
            catch (Exception ex)
            {
                var errorPara = new Paragraph
                {
                    FontSize = 10,
                    Margin = new Thickness(0, 10, 0, 5),
                    Foreground = Brushes.Red
                };
                errorPara.Inlines.Add(new Run("Ошибка при формировании отчета: " + ex.Message));
                ReportDocument.Blocks.Add(errorPara);
            }
        }

        private string GetReportTitle()
        {
            switch (currentReportType)
            {
                case "Olympiad":
                    return "Сводный по мероприятиям";
                case "Student":
                    if (currentStudentData?.Student != null)
                        return $"{currentStudentData.Student.last_name} {currentStudentData.Student.first_name} {currentStudentData.Student.middle_name}".Trim();
                    var student = allStudents.FirstOrDefault(s => s.student_id == selectedStudentId);
                    if (student != null)
                        return $"{student.last_name} {student.first_name} {student.middle_name}".Trim();
                    break;
                case "Group":
                    if (currentGroupData?.Group != null)
                        return "Группа " + currentGroupData.Group.group_name;
                    var group = allGroups.FirstOrDefault(g => g.group_id == selectedGroupId);
                    if (group != null)
                        return "Группа " + group.group_name;
                    break;
            }
            return "";
        }

        private void DisplayOlympiadTableInFlowDocument(List<StudentEvent> participations)
        {
            var table = new Table();
            table.CellSpacing = 0;
            table.Background = Brushes.White;
            table.Margin = new Thickness(0, 10, 0, 20);
            table.Columns.Add(new TableColumn { Width = new GridLength(150, GridUnitType.Pixel) });
            table.Columns.Add(new TableColumn { Width = new GridLength(100, GridUnitType.Pixel) });
            table.Columns.Add(new TableColumn { Width = new GridLength(80, GridUnitType.Pixel) });
            table.Columns.Add(new TableColumn { Width = new GridLength(120, GridUnitType.Pixel) });

            var headerRowGroup = new TableRowGroup();
            var headerRow = new TableRow();
            headerRow.Background = HeaderBackground;
            string[] headers = { "Название", "Учащиеся", "Результат", "Номинация" };
            foreach (var header in headers)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                headerRow.Cells.Add(headerCell);
            }
            headerRowGroup.Rows.Add(headerRow);

            var dataRowGroup = new TableRowGroup();
            if (!participations.Any())
            {
                var emptyRow = new TableRow();
                var emptyCell = new TableCell(new Paragraph(new Run("Нет данных по выбранным критериям")));
                emptyCell.ColumnSpan = 4;
                emptyCell.TextAlignment = TextAlignment.Center;
                emptyCell.Padding = new Thickness(5);
                emptyCell.FontStyle = FontStyles.Italic;
                emptyRow.Cells.Add(emptyCell);
                dataRowGroup.Rows.Add(emptyRow);
            }
            else
            {
                var groupedByEvent = participations
                    .GroupBy(p => p.Event)
                    .OrderByDescending(g => g.Key.event_date)
                    .ToList();

                int rowIndex = 0;
                foreach (var group in groupedByEvent)
                {
                    var eventItem = group.Key;
                    var students = group.ToList();
                    bool isFirstStudent = true;
                    foreach (var participation in students)
                    {
                        var dataRow = new TableRow();
                        dataRow.Background = (rowIndex % 2 == 0) ? RowBackground : AlternatingRowBackground;

                        var nameCell = new TableCell(new Paragraph(new Run(isFirstStudent ? eventItem.event_name : "")));
                        nameCell.Padding = new Thickness(5);
                        nameCell.BorderBrush = Brushes.Black;
                        nameCell.BorderThickness = new Thickness(1);
                        if (isFirstStudent)
                        {
                            nameCell.FontWeight = FontWeights.Bold;
                        }
                        dataRow.Cells.Add(nameCell);

                        var studentName = $"{participation.Student?.last_name} {participation.Student?.first_name}".Trim();
                        var studentCell = new TableCell(new Paragraph(new Run(studentName)));
                        studentCell.Padding = new Thickness(5);
                        studentCell.BorderBrush = Brushes.Black;
                        studentCell.BorderThickness = new Thickness(1);
                        dataRow.Cells.Add(studentCell);

                        var resultCell = new TableCell(new Paragraph(new Run(participation.result ?? "")));
                        resultCell.Padding = new Thickness(5);
                        resultCell.BorderBrush = Brushes.Black;
                        resultCell.BorderThickness = new Thickness(1);
                        resultCell.TextAlignment = TextAlignment.Center;
                        dataRow.Cells.Add(resultCell);

                        var nominations = eventItem.nominations ?? "";
                        var firstNomination = nominations.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                            .FirstOrDefault() ?? "";
                        var nominationCell = new TableCell(new Paragraph(new Run(firstNomination.Trim())));
                        nominationCell.Padding = new Thickness(5);
                        nominationCell.BorderBrush = Brushes.Black;
                        nominationCell.BorderThickness = new Thickness(1);
                        dataRow.Cells.Add(nominationCell);

                        dataRowGroup.Rows.Add(dataRow);
                        isFirstStudent = false;
                        rowIndex++;
                    }
                }
            }
            table.RowGroups.Add(headerRowGroup);
            table.RowGroups.Add(dataRowGroup);
            ReportDocument.Blocks.Add(table);

            var totalEvents = participations.Select(p => p.event_id).Distinct().Count();
            var totalStudents = participations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = participations.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));

            var stats = new Paragraph
            {
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 5)
            };
            stats.Inlines.Add(new Run("СТАТИСТИКА:"));
            ReportDocument.Blocks.Add(stats);

            var statsList = new List
            {
                MarkerStyle = TextMarkerStyle.Disc,
                Margin = new Thickness(20, 0, 0, 10)
            };
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Количество мероприятий в период: {totalEvents}"))));
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Количество учащихся: {totalStudents}"))));
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Количество призовых мест: {prizePlaces}"))));
            ReportDocument.Blocks.Add(statsList);

            var signature = new Paragraph
            {
                FontSize = 11,
                TextAlignment = TextAlignment.Right,
                Margin = new Thickness(0, 20, 0, 10)
            };
            signature.Inlines.Add(new Run("Методист Е.П. Войтик"));
            ReportDocument.Blocks.Add(signature);
        }

        private void DisplayStudentReportInFlowDocument(StudentReportData data)
        {
            if (data.Student == null) return;

            string groupName = data.GroupName ?? "Не указана";
            var studentInfo = new Paragraph
            {
                FontSize = 12,
                TextAlignment = TextAlignment.Left,
                Margin = new Thickness(0, 0, 0, 20)
            };
            studentInfo.Inlines.Add(new Run($"Курс: {data.Student.course_number}"));
            studentInfo.Inlines.Add(new Run(" | "));
            studentInfo.Inlines.Add(new Run($"Группа: {groupName}"));
            ReportDocument.Blocks.Add(studentInfo);

            var eventsTable = new Table();
            eventsTable.CellSpacing = 0;
            eventsTable.Background = Brushes.White;
            eventsTable.Margin = new Thickness(0, 10, 0, 20);
            eventsTable.Columns.Add(new TableColumn { Width = new GridLength(200, GridUnitType.Pixel) });
            eventsTable.Columns.Add(new TableColumn { Width = new GridLength(100, GridUnitType.Pixel) });
            eventsTable.Columns.Add(new TableColumn { Width = new GridLength(80, GridUnitType.Pixel) });
            eventsTable.Columns.Add(new TableColumn { Width = new GridLength(120, GridUnitType.Pixel) });

            var headerRow = new TableRow();
            headerRow.Background = HeaderBackground;
            string[] headers = { "Мероприятие", "Дата", "Результат", "Уровень" };
            foreach (var header in headers)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                headerRow.Cells.Add(headerCell);
            }
            eventsTable.RowGroups.Add(new TableRowGroup());
            eventsTable.RowGroups[0].Rows.Add(headerRow);

            if (data.Events.Any())
            {
                int rowIndex = 0;
                foreach (var participation in data.Events)
                {
                    var row = new TableRow();
                    row.Background = (rowIndex % 2 == 0) ? RowBackground : AlternatingRowBackground;

                    var nameCell = new TableCell(new Paragraph(new Run(participation.Event?.event_name ?? "")));
                    nameCell.Padding = new Thickness(5);
                    nameCell.BorderBrush = Brushes.Black;
                    nameCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(nameCell);

                    var dateCell = new TableCell(new Paragraph(new Run(participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "")));
                    dateCell.Padding = new Thickness(5);
                    dateCell.BorderBrush = Brushes.Black;
                    dateCell.BorderThickness = new Thickness(1);
                    dateCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(dateCell);

                    var resultCell = new TableCell(new Paragraph(new Run(participation.result ?? "")));
                    resultCell.Padding = new Thickness(5);
                    resultCell.BorderBrush = Brushes.Black;
                    resultCell.BorderThickness = new Thickness(1);
                    resultCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(resultCell);

                    var levelCell = new TableCell(new Paragraph(new Run(participation.Event?.event_level ?? "")));
                    levelCell.Padding = new Thickness(5);
                    levelCell.BorderBrush = Brushes.Black;
                    levelCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(levelCell);

                    eventsTable.RowGroups[0].Rows.Add(row);
                    rowIndex++;
                }
            }
            else
            {
                var emptyRow = new TableRow();
                var emptyCell = new TableCell(new Paragraph(new Run("Нет данных об участии в мероприятиях")));
                emptyCell.ColumnSpan = 4;
                emptyCell.TextAlignment = TextAlignment.Center;
                emptyCell.Padding = new Thickness(5);
                emptyCell.FontStyle = FontStyles.Italic;
                emptyRow.Cells.Add(emptyCell);
                eventsTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(eventsTable);

            var olympiadStats = new Paragraph
            {
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 5)
            };
            olympiadStats.Inlines.Add(new Run("УЧАСТИЕ В МЕРОПРИЯТИЯХ:"));
            ReportDocument.Blocks.Add(olympiadStats);

            var olympiadStatsList = new List
            {
                MarkerStyle = TextMarkerStyle.Disc,
                Margin = new Thickness(20, 0, 0, 10)
            };
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Всего мероприятий: {data.Events.Count}"))));
            var prizeCount = data.Events.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Призовые места: {prizeCount}"))));
            ReportDocument.Blocks.Add(olympiadStatsList);

            var honorTitle = new Paragraph
            {
                FontSize = 12,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 10)
            };
            honorTitle.Inlines.Add(new Run("ЗАНЕСЕНИЕ НА ДОСКУ ПОЧЕТА:"));
            ReportDocument.Blocks.Add(honorTitle);

            var honorTable = new Table();
            honorTable.CellSpacing = 0;
            honorTable.Background = Brushes.White;
            honorTable.Margin = new Thickness(0, 10, 0, 20);
            honorTable.Columns.Add(new TableColumn { Width = new GridLength(150, GridUnitType.Pixel) });
            honorTable.Columns.Add(new TableColumn { Width = new GridLength(200, GridUnitType.Pixel) });

            var honorHeaderRow = new TableRow();
            honorHeaderRow.Background = HeaderBackground;
            string[] honorHeaders = { "Дата занесения", "Основание" };
            foreach (var header in honorHeaders)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                honorHeaderRow.Cells.Add(headerCell);
            }
            honorTable.RowGroups.Add(new TableRowGroup());
            honorTable.RowGroups[0].Rows.Add(honorHeaderRow);

            if (data.HonorBoardEntries.Any())
            {
                int rowIndex = 0;
                foreach (var honor in data.HonorBoardEntries)
                {
                    var row = new TableRow();
                    row.Background = (rowIndex % 2 == 0) ? RowBackground : AlternatingRowBackground;

                    var dateCell = new TableCell(new Paragraph(new Run(honor.placement_date.ToString("dd.MM.yyyy"))));
                    dateCell.Padding = new Thickness(5);
                    dateCell.BorderBrush = Brushes.Black;
                    dateCell.BorderThickness = new Thickness(1);
                    dateCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(dateCell);

                    var reasonCell = new TableCell(new Paragraph(new Run("За успехи в учебной деятельности")));
                    reasonCell.Padding = new Thickness(5);
                    reasonCell.BorderBrush = Brushes.Black;
                    reasonCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(reasonCell);

                    honorTable.RowGroups[0].Rows.Add(row);
                    rowIndex++;
                }
            }
            else
            {
                var emptyRow = new TableRow();
                var emptyCell = new TableCell(new Paragraph(new Run("Нет записей на доске почета")));
                emptyCell.ColumnSpan = 2;
                emptyCell.TextAlignment = TextAlignment.Center;
                emptyCell.Padding = new Thickness(5);
                emptyCell.FontStyle = FontStyles.Italic;
                emptyRow.Cells.Add(emptyCell);
                honorTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(honorTable);

            var honorStats = new Paragraph
            {
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 5)
            };
            honorStats.Inlines.Add(new Run("ДОСКА ПОЧЕТА:"));
            ReportDocument.Blocks.Add(honorStats);

            var honorStatsList = new List
            {
                MarkerStyle = TextMarkerStyle.Disc,
                Margin = new Thickness(20, 0, 0, 10)
            };
            honorStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Всего записей: {data.HonorBoardEntries.Count}"))));
            ReportDocument.Blocks.Add(honorStatsList);

            var signature = new Paragraph
            {
                FontSize = 11,
                TextAlignment = TextAlignment.Right,
                Margin = new Thickness(0, 20, 0, 10)
            };
            signature.Inlines.Add(new Run("Методист Е.П. Войтик"));
            ReportDocument.Blocks.Add(signature);
        }

        private void DisplayGroupReportInFlowDocument(GroupReportData data)
        {
            if (data.Group == null) return;

            var groupInfo = new Paragraph
            {
                FontSize = 12,
                TextAlignment = TextAlignment.Left,
                Margin = new Thickness(0, 0, 0, 20)
            };
            groupInfo.Inlines.Add(new Run($"Всего студентов в группе: {data.Students.Count}"));
            ReportDocument.Blocks.Add(groupInfo);

            var participationsTable = new Table();
            participationsTable.CellSpacing = 0;
            participationsTable.Background = Brushes.White;
            participationsTable.Margin = new Thickness(0, 10, 0, 20);
            participationsTable.Columns.Add(new TableColumn { Width = new GridLength(150, GridUnitType.Pixel) });
            participationsTable.Columns.Add(new TableColumn { Width = new GridLength(120, GridUnitType.Pixel) });
            participationsTable.Columns.Add(new TableColumn { Width = new GridLength(100, GridUnitType.Pixel) });
            participationsTable.Columns.Add(new TableColumn { Width = new GridLength(80, GridUnitType.Pixel) });

            var headerRow = new TableRow();
            headerRow.Background = HeaderBackground;
            string[] headers = { "Мероприятие", "Дата", "Учащийся", "Результат" };
            foreach (var header in headers)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                headerRow.Cells.Add(headerCell);
            }
            participationsTable.RowGroups.Add(new TableRowGroup());
            participationsTable.RowGroups[0].Rows.Add(headerRow);

            if (data.Participations.Any())
            {
                int rowIndex = 0;
                foreach (var participation in data.Participations)
                {
                    var row = new TableRow();
                    row.Background = (rowIndex % 2 == 0) ? RowBackground : AlternatingRowBackground;

                    var nameCell = new TableCell(new Paragraph(new Run(participation.Event?.event_name ?? "")));
                    nameCell.Padding = new Thickness(5);
                    nameCell.BorderBrush = Brushes.Black;
                    nameCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(nameCell);

                    var dateCell = new TableCell(new Paragraph(new Run(participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "")));
                    dateCell.Padding = new Thickness(5);
                    dateCell.BorderBrush = Brushes.Black;
                    dateCell.BorderThickness = new Thickness(1);
                    dateCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(dateCell);

                    var studentName = $"{participation.Student?.last_name} {participation.Student?.first_name}".Trim();
                    var studentCell = new TableCell(new Paragraph(new Run(studentName)));
                    studentCell.Padding = new Thickness(5);
                    studentCell.BorderBrush = Brushes.Black;
                    studentCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(studentCell);

                    var resultCell = new TableCell(new Paragraph(new Run(participation.result ?? "")));
                    resultCell.Padding = new Thickness(5);
                    resultCell.BorderBrush = Brushes.Black;
                    resultCell.BorderThickness = new Thickness(1);
                    resultCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(resultCell);

                    participationsTable.RowGroups[0].Rows.Add(row);
                    rowIndex++;
                }
            }
            else
            {
                var emptyRow = new TableRow();
                var emptyCell = new TableCell(new Paragraph(new Run("Нет данных об участии в мероприятиях")));
                emptyCell.ColumnSpan = 4;
                emptyCell.TextAlignment = TextAlignment.Center;
                emptyCell.Padding = new Thickness(5);
                emptyCell.FontStyle = FontStyles.Italic;
                emptyRow.Cells.Add(emptyCell);
                participationsTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(participationsTable);

            var olympiadStats = new Paragraph
            {
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 5)
            };
            olympiadStats.Inlines.Add(new Run("УЧАСТИЕ В МЕРОПРИЯТИЯХ:"));
            ReportDocument.Blocks.Add(olympiadStats);

            var totalEvents = data.Participations.Select(p => p.event_id).Distinct().Count();
            var activeStudents = data.Participations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = data.Participations.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));

            var olympiadStatsList = new List
            {
                MarkerStyle = TextMarkerStyle.Disc,
                Margin = new Thickness(20, 0, 0, 10)
            };
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Всего мероприятий: {totalEvents}"))));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Активных студентов: {activeStudents}"))));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Призовые места: {prizePlaces}"))));
            ReportDocument.Blocks.Add(olympiadStatsList);

            var honorTitle = new Paragraph
            {
                FontSize = 12,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 10)
            };
            honorTitle.Inlines.Add(new Run("ЗАНЕСЕНИЕ НА ДОСКУ ПОЧЕТА:"));
            ReportDocument.Blocks.Add(honorTitle);

            var honorTable = new Table();
            honorTable.CellSpacing = 0;
            honorTable.Background = Brushes.White;
            honorTable.Margin = new Thickness(0, 10, 0, 20);
            honorTable.Columns.Add(new TableColumn { Width = new GridLength(200, GridUnitType.Pixel) });
            honorTable.Columns.Add(new TableColumn { Width = new GridLength(150, GridUnitType.Pixel) });

            var honorHeaderRow = new TableRow();
            honorHeaderRow.Background = HeaderBackground;
            string[] honorHeaders = { "Студент", "Дата занесения" };
            foreach (var header in honorHeaders)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                honorHeaderRow.Cells.Add(headerCell);
            }
            honorTable.RowGroups.Add(new TableRowGroup());
            honorTable.RowGroups[0].Rows.Add(honorHeaderRow);

            if (data.HonorBoardEntries.Any())
            {
                int rowIndex = 0;
                foreach (var honor in data.HonorBoardEntries)
                {
                    var row = new TableRow();
                    row.Background = (rowIndex % 2 == 0) ? RowBackground : AlternatingRowBackground;

                    var studentName = $"{honor.Student?.last_name} {honor.Student?.first_name}".Trim();
                    var studentCell = new TableCell(new Paragraph(new Run(studentName)));
                    studentCell.Padding = new Thickness(5);
                    studentCell.BorderBrush = Brushes.Black;
                    studentCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(studentCell);

                    var dateCell = new TableCell(new Paragraph(new Run(honor.placement_date.ToString("dd.MM.yyyy"))));
                    dateCell.Padding = new Thickness(5);
                    dateCell.BorderBrush = Brushes.Black;
                    dateCell.BorderThickness = new Thickness(1);
                    dateCell.TextAlignment = TextAlignment.Center;
                    row.Cells.Add(dateCell);

                    honorTable.RowGroups[0].Rows.Add(row);
                    rowIndex++;
                }
            }
            else
            {
                var emptyRow = new TableRow();
                var emptyCell = new TableCell(new Paragraph(new Run("Нет записей на доске почета")));
                emptyCell.ColumnSpan = 2;
                emptyCell.TextAlignment = TextAlignment.Center;
                emptyCell.Padding = new Thickness(5);
                emptyCell.FontStyle = FontStyles.Italic;
                emptyRow.Cells.Add(emptyCell);
                honorTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(honorTable);

            var honorStats = new Paragraph
            {
                FontSize = 11,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 20, 0, 5)
            };
            honorStats.Inlines.Add(new Run("ДОСКА ПОЧЕТА:"));
            ReportDocument.Blocks.Add(honorStats);

            var honorStatsList = new List
            {
                MarkerStyle = TextMarkerStyle.Disc,
                Margin = new Thickness(20, 0, 0, 10)
            };
            honorStatsList.ListItems.Add(new ListItem(new Paragraph(new Run($"Всего записей: {data.HonorBoardEntries.Count}"))));
            ReportDocument.Blocks.Add(honorStatsList);

            var signature = new Paragraph
            {
                FontSize = 11,
                TextAlignment = TextAlignment.Right,
                Margin = new Thickness(0, 20, 0, 10)
            };
            signature.Inlines.Add(new Run("Методист Е.П. Войтик"));
            ReportDocument.Blocks.Add(signature);
        }

        private void ExportWordBtn_Click(object sender, RoutedEventArgs e)
        {
            if (!isReportGenerated)
            {
                CustomMessageBox.Show("Сначала сформируйте отчет!", "Внимание",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                return;
            }
            try
            {
                SaveFileDialog dialog = new SaveFileDialog
                {
                    Filter = "Word документы (*.docx)|*.docx",
                    FileName = GetReportFileName(),
                    DefaultExt = ".docx"
                };
                if (dialog.ShowDialog() == true)
                {
                    ExportToWordDocument(dialog.FileName);
                    CustomMessageBox.Show("Word отчет успешно сохранен!", "Успех",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка при экспорте в Word: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private string GetReportFileName()
        {
            string prefix;
            switch (currentReportType)
            {
                case "Olympiad":
                    prefix = "Отчет_Мероприятия";
                    break;
                case "Student":
                    prefix = "Отчет_Студент";
                    break;
                case "Group":
                    prefix = "Отчет_Группа";
                    break;
                default:
                    prefix = "Отчет";
                    break;
            }
            return $"{prefix}_{DateTime.Now:yyyyMMdd_HHmm}.docx";
        }

        private void ExportToWordDocument(string filePath)
        {
            Word.Application wordApp = null;
            Word.Document wordDoc = null;
            try
            {
                wordApp = new Word.Application();
                wordApp.Visible = false;
                wordApp.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;

                string templatePath = GetTemplatePath();

                if (!File.Exists(templatePath))
                {
                    throw new FileNotFoundException($"Шаблон не найден: {templatePath}");
                }

                wordDoc = wordApp.Documents.Add(templatePath);

                switch (currentReportType)
                {
                    case "Olympiad":
                        FillOlympiadTemplate(wordDoc);
                        break;
                    case "Student":
                        FillStudentTemplate(wordDoc);
                        break;
                    case "Group":
                        FillGroupTemplate(wordDoc);
                        break;
                }

                object fileName = filePath;
                wordDoc.SaveAs2(ref fileName);
                wordDoc.Close();
                wordApp.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            }
            catch (Exception ex)
            {
                if (wordDoc != null)
                {
                    wordDoc.Close(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                }
                if (wordApp != null)
                {
                    wordApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
                }
                throw new Exception("Ошибка при создании Word документа: " + ex.Message);
            }
        }

        private string GetTemplatePath()
        {
            string templateName;
            switch (currentReportType)
            {
                case "Olympiad":
                    templateName = "ReportEventsTemplate.docx";
                    break;
                case "Student":
                    templateName = "ReportStudentTemplate.docx";
                    break;
                case "Group":
                    templateName = "ReportGroupTemplate.docx";
                    break;
                default:
                    templateName = "ReportEventsTemplate.docx";
                    break;
            }
            return Path.Combine(TemplatesPath, templateName);
        }

        private void FillOlympiadTemplate(Word.Document wordDoc)
        {
            SetBookmarkText(wordDoc, "ReportTitle", "Сводный по мероприятиям\n");
            SetBookmarkText(wordDoc, "StartDate", startDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "EndDate", endDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "GenerationDate", DateTime.Now.ToString("dd.MM.yyyy HH:mm"));

            var totalEvents = currentParticipations.Select(p => p.event_id).Distinct().Count();
            var totalStudents = currentParticipations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = currentParticipations.Count(p => p.result != null &&
                (p.result.Contains("1 место") || p.result.Contains("2 место") ||
                 p.result.Contains("3 место") || p.result.Contains("Победитель")));

            SetBookmarkText(wordDoc, "TotalEvents", totalEvents.ToString());
            SetBookmarkText(wordDoc, "TotalStudents", totalStudents.ToString());
            SetBookmarkText(wordDoc, "PrizePlaces", prizePlaces.ToString());

            if (TryGetBookmarkRange(wordDoc, "ReportTable", out Word.Range tableRange))
            {
                CreateOlympiadTable(wordDoc, tableRange, currentParticipations);
            }
        }

        private void FillStudentTemplate(Word.Document wordDoc)
        {
            if (currentStudentData?.Student == null) return;

            string fullName = $"{currentStudentData.Student.last_name} {currentStudentData.Student.first_name} {currentStudentData.Student.middle_name}".Trim();
            SetBookmarkText(wordDoc, "StudentName", fullName + "\n");
            SetBookmarkText(wordDoc, "StartDate", startDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "EndDate", endDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "GenerationDate", DateTime.Now.ToString("dd.MM.yyyy HH:mm"));

            string groupName = currentStudentData.GroupName ?? "Не указана";
            SetBookmarkText(wordDoc, "StudentInfo", $"Курс: {currentStudentData.Student.course_number} | Группа: {groupName}");

            var totalEvents = currentStudentData.Events.Count;
            var prizePlaces = currentStudentData.Events.Count(p => p.result != null &&
                (p.result.Contains("1 место") || p.result.Contains("2 место") ||
                 p.result.Contains("3 место") || p.result.Contains("Победитель")));
            var totalHonorRecords = currentStudentData.HonorBoardEntries.Count;

            SetBookmarkText(wordDoc, "TotalEvents", totalEvents.ToString());
            SetBookmarkText(wordDoc, "PrizePlaces", prizePlaces.ToString());
            SetBookmarkText(wordDoc, "TotalHonorRecords", totalHonorRecords.ToString());

            if (TryGetBookmarkRange(wordDoc, "EventsTable", out Word.Range eventsTableRange))
            {
                CreateStudentEventsTable(wordDoc, eventsTableRange, currentStudentData.Events);
            }

            if (TryGetBookmarkRange(wordDoc, "HonorTable", out Word.Range honorTableRange))
            {
                CreateStudentHonorTable(wordDoc, honorTableRange, currentStudentData.HonorBoardEntries);
            }
        }

        private void FillGroupTemplate(Word.Document wordDoc)
        {
            if (currentGroupData?.Group == null) return;

            SetBookmarkText(wordDoc, "GroupName", currentGroupData.Group.group_name + "\n");
            SetBookmarkText(wordDoc, "StartDate", startDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "EndDate", endDate.ToString("dd.MM.yyyy"));
            SetBookmarkText(wordDoc, "GenerationDate", DateTime.Now.ToString("dd.MM.yyyy HH:mm"));

            SetBookmarkText(wordDoc, "TotalStudents", currentGroupData.Students.Count.ToString());

            var totalEvents = currentGroupData.Participations.Select(p => p.event_id).Distinct().Count();
            var activeStudents = currentGroupData.Participations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = currentGroupData.Participations.Count(p => p.result != null &&
                (p.result.Contains("1 место") || p.result.Contains("2 место") ||
                 p.result.Contains("3 место") || p.result.Contains("Победитель")));
            var totalHonorRecords = currentGroupData.HonorBoardEntries.Count;

            SetBookmarkText(wordDoc, "TotalEvents", totalEvents.ToString());
            SetBookmarkText(wordDoc, "ActiveStudents", activeStudents.ToString());
            SetBookmarkText(wordDoc, "PrizePlaces", prizePlaces.ToString());
            SetBookmarkText(wordDoc, "TotalHonorRecords", totalHonorRecords.ToString());

            if (TryGetBookmarkRange(wordDoc, "ParticipationsTable", out Word.Range participationsTableRange))
            {
                CreateGroupParticipationsTable(wordDoc, participationsTableRange, currentGroupData.Participations);
            }

            if (TryGetBookmarkRange(wordDoc, "GroupHonorTable", out Word.Range honorTableRange))
            {
                CreateGroupHonorTable(wordDoc, honorTableRange, currentGroupData.HonorBoardEntries);
            }
        }

        private void SetBookmarkText(Word.Document wordDoc, string bookmarkName, string text)
        {
            if (wordDoc.Bookmarks.Exists(bookmarkName))
            {
                var bookmarkRange = wordDoc.Bookmarks[bookmarkName].Range;
                bookmarkRange.Text = text;
                wordDoc.Bookmarks.Add(bookmarkName, bookmarkRange);
            }
        }

        private bool TryGetBookmarkRange(Word.Document wordDoc, string bookmarkName, out Word.Range range)
        {
            range = null;
            if (wordDoc.Bookmarks.Exists(bookmarkName))
            {
                range = wordDoc.Bookmarks[bookmarkName].Range;
                return true;
            }
            return false;
        }

        private void CreateOlympiadTable(Word.Document wordDoc, Word.Range range, List<StudentEvent> participations)
        {
            if (participations == null || !participations.Any())
            {
                range.Text = "Нет данных по выбранным критериям";
                return;
            }

            var groupedByEvent = participations
                .GroupBy(p => p.Event)
                .OrderByDescending(g => g.Key.event_date)
                .ToList();

            int totalRows = 1;
            foreach (var group in groupedByEvent)
            {
                totalRows += group.Count();
            }

            Word.Table table = wordDoc.Tables.Add(range, totalRows, 4);
            table.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            table.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

            string[] headers = { "Название", "Учащиеся", "Результат", "Номинация" };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = table.Cell(1, i + 1);
                cell.Range.Text = headers[i];
                cell.Range.Font.Bold = 1;
                cell.Range.Font.Size = 11;
                cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                var customColor = (Word.WdColor)(255 << 16 | 163 << 8 | 170);
                cell.Shading.BackgroundPatternColor = customColor;
            }

            int currentRow = 2;
            foreach (var group in groupedByEvent)
            {
                var eventItem = group.Key;
                var students = group.ToList();
                bool isFirstStudent = true;
                foreach (var participation in students)
                {
                    var studentName = $"{participation.Student?.last_name} {participation.Student?.first_name}".Trim();

                    table.Cell(currentRow, 1).Range.Text = isFirstStudent ? eventItem.event_name : "";
                    table.Cell(currentRow, 2).Range.Text = studentName;
                    table.Cell(currentRow, 3).Range.Text = participation.result ?? "";
                    table.Cell(currentRow, 3).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    var nominations = eventItem.nominations ?? "";
                    var firstNomination = nominations.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                        .FirstOrDefault() ?? "";
                    table.Cell(currentRow, 4).Range.Text = firstNomination.Trim();

                    currentRow++;
                    isFirstStudent = false;
                }
            }
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
        }

        private void CreateStudentEventsTable(Word.Document wordDoc, Word.Range range, List<StudentEvent> events)
        {
            if (events == null || !events.Any())
            {
                range.Text = "Нет данных об участии в мероприятиях";
                return;
            }

            Word.Table table = wordDoc.Tables.Add(range, events.Count + 1, 4);
            table.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            table.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

            string[] headers = { "Мероприятие", "Дата", "Результат", "Уровень" };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = table.Cell(1, i + 1);
                cell.Range.Text = headers[i];
                cell.Range.Font.Bold = 1;
                cell.Range.Font.Size = 11;
                cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                var customColor = (Word.WdColor)(255 << 16 | 163 << 8 | 170);
                cell.Shading.BackgroundPatternColor = customColor;
            }

            int currentRow = 2;
            foreach (var participation in events)
            {
                table.Cell(currentRow, 1).Range.Text = participation.Event?.event_name ?? "";
                table.Cell(currentRow, 2).Range.Text = participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "";
                table.Cell(currentRow, 3).Range.Text = participation.result ?? "";
                table.Cell(currentRow, 4).Range.Text = participation.Event?.event_level ?? "";
                currentRow++;
            }
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
        }

        private void CreateStudentHonorTable(Word.Document wordDoc, Word.Range range, List<HonorBoard> honorEntries)
        {
            if (honorEntries == null || !honorEntries.Any())
            {
                range.Text = "Нет записей на доске почета";
                return;
            }

            Word.Table table = wordDoc.Tables.Add(range, honorEntries.Count + 1, 2);
            table.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            table.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

            string[] headers = { "Дата занесения", "Основание" };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = table.Cell(1, i + 1);
                cell.Range.Text = headers[i];
                cell.Range.Font.Bold = 1;
                cell.Range.Font.Size = 11;
                cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                var customColor = (Word.WdColor)(255 << 16 | 163 << 8 | 170);
                cell.Shading.BackgroundPatternColor = customColor;
            }

            int currentRow = 2;
            foreach (var honor in honorEntries)
            {
                table.Cell(currentRow, 1).Range.Text = honor.placement_date.ToString("dd.MM.yyyy");
                table.Cell(currentRow, 2).Range.Text = "За успехи в учебной деятельности";
                currentRow++;
            }
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
        }

        private void CreateGroupParticipationsTable(Word.Document wordDoc, Word.Range range, List<StudentEvent> participations)
        {
            if (participations == null || !participations.Any())
            {
                range.Text = "Нет данных об участии в мероприятиях";
                return;
            }

            Word.Table table = wordDoc.Tables.Add(range, participations.Count + 1, 4);
            table.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            table.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

            string[] headers = { "Мероприятие", "Дата", "Учащийся", "Результат" };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = table.Cell(1, i + 1);
                cell.Range.Text = headers[i];
                cell.Range.Font.Bold = 1;
                cell.Range.Font.Size = 11;
                cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                var customColor = (Word.WdColor)(255 << 16 | 163 << 8 | 170);
                cell.Shading.BackgroundPatternColor = customColor;
            }

            int currentRow = 2;
            foreach (var participation in participations)
            {
                table.Cell(currentRow, 1).Range.Text = participation.Event?.event_name ?? "";
                table.Cell(currentRow, 2).Range.Text = participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "";
                table.Cell(currentRow, 3).Range.Text = $"{participation.Student?.last_name} {participation.Student?.first_name}".Trim();
                table.Cell(currentRow, 4).Range.Text = participation.result ?? "";
                currentRow++;
            }
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
        }

        private void CreateGroupHonorTable(Word.Document wordDoc, Word.Range range, List<HonorBoard> honorEntries)
        {
            if (honorEntries == null || !honorEntries.Any())
            {
                range.Text = "Нет записей на доске почета";
                return;
            }

            Word.Table table = wordDoc.Tables.Add(range, honorEntries.Count + 1, 2);
            table.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            table.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

            string[] headers = { "Студент", "Дата занесения" };
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = table.Cell(1, i + 1);
                cell.Range.Text = headers[i];
                cell.Range.Font.Bold = 1;
                cell.Range.Font.Size = 11;
                cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                var customColor = (Word.WdColor)(255 << 16 | 163 << 8 | 170);
                cell.Shading.BackgroundPatternColor = customColor;
            }

            int currentRow = 2;
            foreach (var honor in honorEntries)
            {
                table.Cell(currentRow, 1).Range.Text = $"{honor.Student?.last_name} {honor.Student?.first_name}".Trim();
                table.Cell(currentRow, 2).Range.Text = honor.placement_date.ToString("dd.MM.yyyy");
                currentRow++;
            }
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
        }

        private void ClearBtn_Click(object sender, RoutedEventArgs e)
        {
            var result = CustomMessageBox.Show("Очистить все параметры?", "Подтверждение",
                CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Question);
            if (result == CustomMessageBoxResult.Yes)
            {
                foreach (var checkBox in specialtyCheckBoxes.Keys)
                {
                    checkBox.IsChecked = false;
                }
                if (Course1 != null) Course1.IsChecked = false;
                if (Course2 != null) Course2.IsChecked = false;
                if (Course3 != null) Course3.IsChecked = false;
                if (Course4 != null) Course4.IsChecked = false;
                startDate = new DateTime(2024, 9, 1);
                endDate = new DateTime(2025, 5, 15);
                UpdateDateTexts();
                UpdateSelectedSpecialties();
                UpdateSelectedCourses();
                StudentComboBox.SelectedIndex = 0;
                GroupComboBox.SelectedIndex = 0;
                isReportGenerated = false;
                UpdateExportButtonsState();
                if (ReportDocument != null)
                    ReportDocument.Blocks.Clear();
            }
        }

        private void SpecialtyCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            UpdateSelectedSpecialties();
        }

        private void CourseCheckBox_Changed(object sender, RoutedEventArgs e)
        {
            UpdateSelectedCourses();
        }

        private void UpdateSelectedSpecialties()
        {
            selectedSpecialties.Clear();
            foreach (var kvp in specialtyCheckBoxes)
            {
                if (kvp.Key.IsChecked == true)
                {
                    selectedSpecialties.Add(kvp.Value);
                }
            }
        }

        private void UpdateSelectedCourses()
        {
            selectedCourses.Clear();
            if (Course1 != null && Course1.IsChecked == true) selectedCourses.Add(1);
            if (Course2 != null && Course2.IsChecked == true) selectedCourses.Add(2);
            if (Course3 != null && Course3.IsChecked == true) selectedCourses.Add(3);
            if (Course4 != null && Course4.IsChecked == true) selectedCourses.Add(4);
        }

        private void DateFromButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = DateFromText;
            ShowDatePicker(startDate);
        }

        private void DateToButton_Click(object sender, RoutedEventArgs e)
        {
            currentDateTextBox = DateToText;
            ShowDatePicker(endDate);
        }

        private void ShowDatePicker(DateTime initialDate)
        {
            DatePickerCalendar.SelectedDate = initialDate;
            DatePickerCalendar.DisplayDate = initialDate;
            if (currentDateTextBox == DateFromText)
            {
                DatePickerPopup.PlacementTarget = DateFromButton;
            }
            else
            {
                DatePickerPopup.PlacementTarget = DateToButton;
            }
            DatePickerPopup.IsOpen = true;
        }

        private void DatePickerCalendar_SelectedDatesChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DatePickerCalendar.SelectedDate.HasValue && currentDateTextBox != null)
            {
                var selectedDate = DatePickerCalendar.SelectedDate.Value;
                if (currentDateTextBox.Name == "DateFromText")
                {
                    startDate = selectedDate;
                }
                else if (currentDateTextBox.Name == "DateToText")
                {
                    endDate = selectedDate;
                }
                currentDateTextBox.Text = selectedDate.ToString("dd.MM.yyyy");
                DatePickerPopup.IsOpen = false;
            }
        }
    }

    public class StudentReportData
    {
        public Student Student { get; set; }
        public List<StudentEvent> Events { get; set; } = new List<StudentEvent>();
        public List<HonorBoard> HonorBoardEntries { get; set; } = new List<HonorBoard>();
        public string GroupName { get; set; } = "";
    }

    public class GroupReportData
    {
        public Group Group { get; set; }
        public List<Student> Students { get; set; } = new List<Student>();
        public List<StudentEvent> Participations { get; set; } = new List<StudentEvent>();
        public List<HonorBoard> HonorBoardEntries { get; set; } = new List<HonorBoard>();
    }
}