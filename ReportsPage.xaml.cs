using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Linq;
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

        private List<string> selectedSpecialties = new List<string>();
        private List<int> selectedCourses = new List<int>();
        private DateTime startDate = new DateTime(2024, 9, 1);
        private DateTime endDate = new DateTime(2025, 5, 15);
        private bool isReportGenerated = false;
        private TextBox currentDateTextBox = null;
        private Dictionary<CheckBox, string> specialtyCheckBoxes = new Dictionary<CheckBox, string>();
        private string currentReportType = "Olympiad";
        private int? selectedStudentId = null;
        private int? selectedGroupId = null;
        private List<Student> allStudents = new List<Student>();
        private List<Group> allGroups = new List<Group>();
        private List<EventType> eventTypes = new List<EventType>();

        // Флаг для отложенного применения типа отчета после загрузки страницы
        private bool _pendingReportTypeSet = false;
        private bool _isPageLoaded = false;

        public ReportsPage()
        {
            InitializeComponent();
            DatePickerCalendar.SelectedDatesChanged += DatePickerCalendar_SelectedDatesChanged;
            UpdateDateTexts();
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        // Конструктор для перехода с других страниц
        public ReportsPage(string reportType) : this()
        {
            currentReportType = reportType;
            _pendingReportTypeSet = true;

            // Получаем переданные ID из статических свойств
            if (reportType == "Student" && SelectedStudentId.HasValue && SelectedStudentId.Value > 0)
            {
                selectedStudentId = SelectedStudentId.Value;
            }
            else if (reportType == "Group" && SelectedGroupId.HasValue && SelectedGroupId.Value > 0)
            {
                selectedGroupId = SelectedGroupId.Value;
            }

            // Очищаем статические свойства после использования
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

            // Устанавливаем выбранного студента если ID передан
            if (selectedStudentId.HasValue && selectedStudentId.Value > 0)
            {
                SetSelectedStudent(selectedStudentId.Value);
            }

            // Устанавливаем выбранную группу если ID передан
            if (selectedGroupId.HasValue && selectedGroupId.Value > 0)
            {
                SetSelectedGroup(selectedGroupId.Value);
            }

            // Применяем тип отчета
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

            // Ждем, пока элементы будут загружены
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

        // Загрузка студентов через хранимую процедуру usp_Students_GetAll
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

        // Загрузка групп через хранимую процедуру usp_Groups_GetAll
        private void LoadGroupsFromDatabase()
        {
            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    var result = db.usp_Groups_GetAll();
                    allGroups = result.Select(r => new Group
                    {
                        group_id = r.group_id,
                        group_name = r.group_name,
                        specialization_id = r.specialization_id,
                        curator_id = r.curator_id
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

        // Загрузка типов мероприятий через хранимую процедуру usp_EventTypes_GetAll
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

        // Загрузка специальностей через хранимую процедуру usp_Specializations_GetAll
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
            // Игнорируем событие при начальной загрузке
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

        // Получение отфильтрованных участий для отчета по мероприятиям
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

            return participations.OrderByDescending(se => se.Event.event_date).ToList();
        }

        // Получение данных для отчета по студенту
        private StudentReportData GetStudentReportData(GenioStudentsEntities db, int studentId)
        {
            var studentResult = db.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();
            Student student = null;
            if (studentResult != null)
            {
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

            var eventsResult = db.usp_StudentEvents_GetByStudentId(studentId);
            var events = eventsResult
                .Where(r => r.event_date >= startDate && r.event_date <= endDate)
                .Select(r => new StudentEvent
                {
                    student_id = r.student_id,
                    event_id = r.event_id,
                    result = r.result,
                    Event = new Event
                    {
                        event_id = r.event_id,
                        event_name = r.event_name,
                        event_date = r.event_date,
                        event_level = r.event_level,
                        event_location = r.event_location
                    }
                }).OrderByDescending(se => se.Event.event_date).ToList();

            var honorResult = db.usp_HonorBoard_GetAll();
            var honorBoardEntries = honorResult
                .Where(h => h.student_id == studentId && h.placement_date >= startDate && h.placement_date <= endDate)
                .Select(h => new HonorBoard
                {
                    honor_id = h.honor_id,
                    student_id = h.student_id,
                    placement_date = h.placement_date
                }).OrderByDescending(h => h.placement_date).ToList();

            return new StudentReportData
            {
                Student = student,
                Events = events,
                HonorBoardEntries = honorBoardEntries
            };
        }

        // Получение данных для отчета по группе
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

            var participations = new List<StudentEvent>();
            foreach (var studentId in studentIds)
            {
                var eventsResult = db.usp_StudentEvents_GetByStudentId(studentId);
                var studentEvents = eventsResult
                    .Where(r => r.event_date >= startDate && r.event_date <= endDate)
                    .Select(r => new StudentEvent
                    {
                        student_id = r.student_id,
                        event_id = r.event_id,
                        result = r.result,
                        Event = new Event
                        {
                            event_id = r.event_id,
                            event_name = r.event_name,
                            event_date = r.event_date,
                            event_level = r.event_level,
                            event_location = r.event_location
                        },
                        Student = students.FirstOrDefault(s => s.student_id == r.student_id)
                    }).ToList();
                participations.AddRange(studentEvents);
            }
            participations = participations.OrderByDescending(p => p.Event.event_date).ToList();

            var honorResult = db.usp_HonorBoard_GetAll();
            var honorBoardEntries = honorResult
                .Where(h => studentIds.Contains(h.student_id) && h.placement_date >= startDate && h.placement_date <= endDate)
                .Select(h => new HonorBoard
                {
                    honor_id = h.honor_id,
                    student_id = h.student_id,
                    placement_date = h.placement_date,
                    Student = students.FirstOrDefault(s => s.student_id == h.student_id)
                }).OrderByDescending(h => h.placement_date).ToList();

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

            var title = new Paragraph
            {
                FontSize = 16,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 10)
            };
            string reportTitle = "";
            switch (currentReportType)
            {
                case "Olympiad": reportTitle = "ОТЧЕТ ПО МЕРОПРИЯТИЯМ"; break;
                case "Student": reportTitle = "ОТЧЕТ ПО УЧАЩЕМУСЯ"; break;
                case "Group": reportTitle = "ОТЧЕТ ПО ГРУППЕ"; break;
            }
            title.Inlines.Add(new Run(reportTitle));
            ReportDocument.Blocks.Add(title);

            var subtitle = new Paragraph
            {
                FontSize = 14,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 10)
            };
            string subtitleText = "";
            switch (currentReportType)
            {
                case "Olympiad":
                    subtitleText = "Сводный по мероприятиям";
                    break;
                case "Student":
                    var student = allStudents.FirstOrDefault(s => s.student_id == selectedStudentId);
                    if (student != null)
                        subtitleText = $"{student.last_name} {student.first_name} {student.middle_name}".Trim();
                    break;
                case "Group":
                    var group = allGroups.FirstOrDefault(g => g.group_id == selectedGroupId);
                    if (group != null)
                        subtitleText = "Группа " + group.group_name;
                    break;
            }
            subtitle.Inlines.Add(new Run(subtitleText));
            ReportDocument.Blocks.Add(subtitle);

            var periodInfo = new Paragraph
            {
                FontSize = 12,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 10)
            };
            periodInfo.Inlines.Add(new Run("Период: " + startDate.ToString("dd.MM.yyyy") + " - " + endDate.ToString("dd.MM.yyyy")));
            ReportDocument.Blocks.Add(periodInfo);

            var dateGenerated = new Paragraph
            {
                FontSize = 11,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 20)
            };
            dateGenerated.Inlines.Add(new Run("Дата формирования: " + DateTime.Now.ToString("dd.MM.yyyy HH:mm")));
            ReportDocument.Blocks.Add(dateGenerated);

            if (currentReportType == "Olympiad")
            {
                var coursesStr = selectedCourses.Any() ? string.Join(", ", selectedCourses) : "Все";
                var specsStr = selectedSpecialties.Any() ? string.Join(", ", selectedSpecialties) : "Все";
                var filtersInfo = new Paragraph
                {
                    FontSize = 11,
                    TextAlignment = TextAlignment.Left,
                    Margin = new Thickness(0, 0, 0, 20)
                };
                filtersInfo.Inlines.Add(new Run("Курсы: " + coursesStr));
                filtersInfo.Inlines.Add(new LineBreak());
                filtersInfo.Inlines.Add(new Run("Специальности: " + specsStr));
                ReportDocument.Blocks.Add(filtersInfo);
            }

            try
            {
                using (var db = new GenioStudentsEntities())
                {
                    switch (currentReportType)
                    {
                        case "Olympiad":
                            var olympiadParticipations = GetFilteredOlympiadParticipations(db);
                            DisplayOlympiadTableInFlowDocument(olympiadParticipations);
                            break;
                        case "Student":
                            if (selectedStudentId.HasValue && selectedStudentId.Value > 0)
                            {
                                var studentData = GetStudentReportData(db, selectedStudentId.Value);
                                DisplayStudentReportInFlowDocument(studentData);
                            }
                            else
                            {
                                var selectedStudent = StudentComboBox.SelectedItem as ComboBoxItem;
                                if (selectedStudent != null && (int)selectedStudent.Tag > 0)
                                {
                                    int studentId = (int)selectedStudent.Tag;
                                    var studentData = GetStudentReportData(db, studentId);
                                    DisplayStudentReportInFlowDocument(studentData);
                                }
                            }
                            break;
                        case "Group":
                            if (selectedGroupId.HasValue && selectedGroupId.Value > 0)
                            {
                                var groupData = GetGroupReportData(db, selectedGroupId.Value);
                                DisplayGroupReportInFlowDocument(groupData);
                            }
                            else
                            {
                                var selectedGroup = GroupComboBox.SelectedItem as ComboBoxItem;
                                if (selectedGroup != null && (int)selectedGroup.Tag > 0)
                                {
                                    int groupId = (int)selectedGroup.Tag;
                                    var groupData = GetGroupReportData(db, groupId);
                                    DisplayGroupReportInFlowDocument(groupData);
                                }
                            }
                            break;
                    }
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
            headerRow.Background = Brushes.LightGray;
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

                foreach (var group in groupedByEvent)
                {
                    var eventItem = group.Key;
                    var students = group.ToList();
                    bool isFirstStudent = true;
                    foreach (var participation in students)
                    {
                        var dataRow = new TableRow();

                        var nameCell = new TableCell(new Paragraph(new Run(isFirstStudent ? eventItem.event_name : "")));
                        nameCell.Padding = new Thickness(5);
                        nameCell.BorderBrush = Brushes.Black;
                        nameCell.BorderThickness = new Thickness(1);
                        if (isFirstStudent)
                        {
                            nameCell.FontWeight = FontWeights.Bold;
                            nameCell.Background = Brushes.LightYellow;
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
                        if (participation.result != null && (participation.result.Contains("1 место") ||
                            participation.result.Contains("2 место") ||
                            participation.result.Contains("3 место") ||
                            participation.result.Contains("Победитель")))
                        {
                            resultCell.Background = Brushes.LightGreen;
                        }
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
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run("Количество мероприятий в период: " + totalEvents))));
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run("Количество учащихся: " + totalStudents))));
            statsList.ListItems.Add(new ListItem(new Paragraph(new Run("Количество призовых мест: " + prizePlaces))));
            ReportDocument.Blocks.Add(statsList);
        }

        private void DisplayStudentReportInFlowDocument(StudentReportData data)
        {
            if (data.Student == null) return;

            string groupName = data.Student.Group?.group_name ?? "Не указана";
            var studentInfo = new Paragraph
            {
                FontSize = 12,
                TextAlignment = TextAlignment.Left,
                Margin = new Thickness(0, 0, 0, 20)
            };
            studentInfo.Inlines.Add(new Run("Курс: " + data.Student.course_number));
            studentInfo.Inlines.Add(new Run(" | "));
            studentInfo.Inlines.Add(new Run("Группа: " + groupName));
            ReportDocument.Blocks.Add(studentInfo);

            var olympiadTable = new Table();
            olympiadTable.CellSpacing = 0;
            olympiadTable.Background = Brushes.White;
            olympiadTable.Margin = new Thickness(0, 10, 0, 20);
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(200, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(100, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(80, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(120, GridUnitType.Pixel) });

            var olympiadHeaderRow = new TableRow();
            olympiadHeaderRow.Background = Brushes.LightGray;
            string[] olympiadHeaders = { "Мероприятие", "Дата", "Результат", "Уровень" };
            foreach (var header in olympiadHeaders)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                olympiadHeaderRow.Cells.Add(headerCell);
            }
            olympiadTable.RowGroups.Add(new TableRowGroup());
            olympiadTable.RowGroups[0].Rows.Add(olympiadHeaderRow);

            if (data.Events.Any())
            {
                foreach (var participation in data.Events)
                {
                    var row = new TableRow();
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
                    if (participation.result != null && (participation.result.Contains("1 место") ||
                        participation.result.Contains("2 место") ||
                        participation.result.Contains("3 место") ||
                        participation.result.Contains("Победитель")))
                    {
                        resultCell.Background = Brushes.LightGreen;
                    }
                    row.Cells.Add(resultCell);

                    var levelCell = new TableCell(new Paragraph(new Run(participation.Event?.event_level ?? "")));
                    levelCell.Padding = new Thickness(5);
                    levelCell.BorderBrush = Brushes.Black;
                    levelCell.BorderThickness = new Thickness(1);
                    row.Cells.Add(levelCell);

                    olympiadTable.RowGroups[0].Rows.Add(row);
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
                olympiadTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(olympiadTable);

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
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Всего мероприятий: " + data.Events.Count))));
            var prizeCount = data.Events.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Призовые места: " + prizeCount))));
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
            honorHeaderRow.Background = Brushes.LightGray;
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
                foreach (var honor in data.HonorBoardEntries)
                {
                    var row = new TableRow();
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
            honorStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Всего записей: " + data.HonorBoardEntries.Count))));
            ReportDocument.Blocks.Add(honorStatsList);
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
            groupInfo.Inlines.Add(new Run("Всего студентов в группе: " + data.Students.Count));
            ReportDocument.Blocks.Add(groupInfo);

            var olympiadTable = new Table();
            olympiadTable.CellSpacing = 0;
            olympiadTable.Background = Brushes.White;
            olympiadTable.Margin = new Thickness(0, 10, 0, 20);
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(150, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(120, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(100, GridUnitType.Pixel) });
            olympiadTable.Columns.Add(new TableColumn { Width = new GridLength(80, GridUnitType.Pixel) });

            var olympiadHeaderRow = new TableRow();
            olympiadHeaderRow.Background = Brushes.LightGray;
            string[] olympiadHeaders = { "Мероприятие", "Дата", "Учащийся", "Результат" };
            foreach (var header in olympiadHeaders)
            {
                var headerCell = new TableCell(new Paragraph(new Run(header)));
                headerCell.FontWeight = FontWeights.Bold;
                headerCell.TextAlignment = TextAlignment.Center;
                headerCell.Padding = new Thickness(5);
                headerCell.BorderBrush = Brushes.Black;
                headerCell.BorderThickness = new Thickness(1);
                olympiadHeaderRow.Cells.Add(headerCell);
            }
            olympiadTable.RowGroups.Add(new TableRowGroup());
            olympiadTable.RowGroups[0].Rows.Add(olympiadHeaderRow);

            if (data.Participations.Any())
            {
                foreach (var participation in data.Participations)
                {
                    var row = new TableRow();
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
                    if (participation.result != null && (participation.result.Contains("1 место") ||
                        participation.result.Contains("2 место") ||
                        participation.result.Contains("3 место") ||
                        participation.result.Contains("Победитель")))
                    {
                        resultCell.Background = Brushes.LightGreen;
                    }
                    row.Cells.Add(resultCell);

                    olympiadTable.RowGroups[0].Rows.Add(row);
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
                olympiadTable.RowGroups[0].Rows.Add(emptyRow);
            }
            ReportDocument.Blocks.Add(olympiadTable);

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
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Всего мероприятий: " + totalEvents))));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Активных студентов: " + activeStudents))));
            olympiadStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Призовые места: " + prizePlaces))));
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
            honorHeaderRow.Background = Brushes.LightGray;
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
                foreach (var honor in data.HonorBoardEntries)
                {
                    var row = new TableRow();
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
            honorStatsList.ListItems.Add(new ListItem(new Paragraph(new Run("Всего записей: " + data.HonorBoardEntries.Count))));
            ReportDocument.Blocks.Add(honorStatsList);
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
                    FileName = "Отчет_" + currentReportType + "_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".docx",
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

        private void ExportToWordDocument(string filePath)
        {
            Word.Application wordApp = null;
            Word.Document wordDoc = null;
            try
            {
                wordApp = new Word.Application();
                wordApp.Visible = false;
                wordDoc = wordApp.Documents.Add();
                wordDoc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.RightMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.TopMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(2.5f);

                using (var db = new GenioStudentsEntities())
                {
                    Word.Paragraph titlePara = wordDoc.Paragraphs.Add();
                    string reportTitle = "";
                    switch (currentReportType)
                    {
                        case "Olympiad": reportTitle = "ОТЧЕТ ПО МЕРОПРИЯТИЯМ"; break;
                        case "Student": reportTitle = "ОТЧЕТ ПО УЧАЩЕМУСЯ"; break;
                        case "Group": reportTitle = "ОТЧЕТ ПО ГРУППЕ"; break;
                    }
                    titlePara.Range.Text = reportTitle;
                    titlePara.Range.Font.Size = 16;
                    titlePara.Range.Font.Bold = 1;
                    titlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    titlePara.Range.InsertParagraphAfter();

                    Word.Paragraph subtitlePara = wordDoc.Paragraphs.Add();
                    string subtitleText = "";
                    switch (currentReportType)
                    {
                        case "Olympiad": subtitleText = "Сводный по мероприятиям"; break;
                        case "Student":
                            var student = allStudents.FirstOrDefault(s => s.student_id == selectedStudentId);
                            if (student != null)
                                subtitleText = $"{student.last_name} {student.first_name} {student.middle_name}".Trim();
                            break;
                        case "Group":
                            var group = allGroups.FirstOrDefault(g => g.group_id == selectedGroupId);
                            if (group != null)
                                subtitleText = "Группа " + group.group_name;
                            break;
                    }
                    subtitlePara.Range.Text = subtitleText;
                    subtitlePara.Range.Font.Size = 14;
                    subtitlePara.Range.Font.Bold = 1;
                    subtitlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    subtitlePara.Range.InsertParagraphAfter();

                    Word.Paragraph periodPara = wordDoc.Paragraphs.Add();
                    periodPara.Range.Text = "Период: " + startDate.ToString("dd.MM.yyyy") + " - " + endDate.ToString("dd.MM.yyyy");
                    periodPara.Range.Font.Size = 12;
                    periodPara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    periodPara.Range.InsertParagraphAfter();

                    Word.Paragraph datePara = wordDoc.Paragraphs.Add();
                    datePara.Range.Text = "Дата формирования: " + DateTime.Now.ToString("dd.MM.yyyy HH:mm");
                    datePara.Range.Font.Size = 11;
                    datePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    datePara.Range.InsertParagraphAfter();

                    wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                    switch (currentReportType)
                    {
                        case "Olympiad":
                            var olympiadParticipations = GetFilteredOlympiadParticipations(db);
                            ExportOlympiadReportToWord(wordApp, wordDoc, olympiadParticipations);
                            break;
                        case "Student":
                            if (selectedStudentId.HasValue && selectedStudentId.Value > 0)
                            {
                                var studentData = GetStudentReportData(db, selectedStudentId.Value);
                                ExportStudentReportToWord(wordApp, wordDoc, studentData);
                            }
                            else
                            {
                                var selectedStudent = StudentComboBox.SelectedItem as ComboBoxItem;
                                if (selectedStudent != null && (int)selectedStudent.Tag > 0)
                                {
                                    int studentId = (int)selectedStudent.Tag;
                                    var studentData = GetStudentReportData(db, studentId);
                                    ExportStudentReportToWord(wordApp, wordDoc, studentData);
                                }
                            }
                            break;
                        case "Group":
                            if (selectedGroupId.HasValue && selectedGroupId.Value > 0)
                            {
                                var groupData = GetGroupReportData(db, selectedGroupId.Value);
                                ExportGroupReportToWord(wordApp, wordDoc, groupData);
                            }
                            else
                            {
                                var selectedGroup = GroupComboBox.SelectedItem as ComboBoxItem;
                                if (selectedGroup != null && (int)selectedGroup.Tag > 0)
                                {
                                    int groupId = (int)selectedGroup.Tag;
                                    var groupData = GetGroupReportData(db, groupId);
                                    ExportGroupReportToWord(wordApp, wordDoc, groupData);
                                }
                            }
                            break;
                    }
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

        private void ExportOlympiadReportToWord(Word.Application wordApp, Word.Document wordDoc, List<StudentEvent> participations)
        {
            if (participations.Any())
            {
                var groupedByEvent = participations
                    .GroupBy(p => p.Event)
                    .OrderByDescending(g => g.Key.event_date)
                    .ToList();

                int totalRows = 1;
                foreach (var group in groupedByEvent)
                {
                    totalRows += group.Count();
                }

                Word.Table wordTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    totalRows, 4);
                wordTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                wordTable.Borders.OutsideLineWidth = Word.WdLineWidth.wdLineWidth050pt;
                wordTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                wordTable.Borders.InsideLineWidth = Word.WdLineWidth.wdLineWidth025pt;

                string[] headers = { "Название", "Учащиеся", "Результат", "Номинация" };
                for (int i = 0; i < headers.Length; i++)
                {
                    wordTable.Cell(1, i + 1).Range.Text = headers[i];
                    wordTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    wordTable.Cell(1, i + 1).Range.Font.Size = 11;
                    wordTable.Cell(1, i + 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    wordTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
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
                        wordTable.Cell(currentRow, 1).Range.Text = isFirstStudent ? eventItem.event_name : "";
                        if (isFirstStudent)
                        {
                            wordTable.Cell(currentRow, 1).Range.Font.Bold = 1;
                            wordTable.Cell(currentRow, 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorLightYellow;
                        }
                        wordTable.Cell(currentRow, 2).Range.Text = studentName;
                        wordTable.Cell(currentRow, 3).Range.Text = participation.result ?? "";
                        wordTable.Cell(currentRow, 3).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        if (participation.result != null && (participation.result.Contains("1 место") ||
                            participation.result.Contains("2 место") ||
                            participation.result.Contains("3 место") ||
                            participation.result.Contains("Победитель")))
                        {
                            wordTable.Cell(currentRow, 3).Shading.BackgroundPatternColor = Word.WdColor.wdColorBrightGreen;
                        }
                        var nominations = eventItem.nominations ?? "";
                        var firstNomination = nominations.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                            .FirstOrDefault() ?? "";
                        wordTable.Cell(currentRow, 4).Range.Text = firstNomination.Trim();

                        for (int i = 1; i <= 4; i++)
                        {
                            wordTable.Cell(currentRow, i).Range.Font.Size = 10;
                            wordTable.Cell(currentRow, i).VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                        }
                        currentRow++;
                        isFirstStudent = false;
                    }
                }
                wordTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            }
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            var totalEvents = participations.Select(p => p.event_id).Distinct().Count();
            var totalStudents = participations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = participations.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));

            Word.Paragraph statsTitlePara = wordDoc.Paragraphs.Add();
            statsTitlePara.Range.Text = "СТАТИСТИКА:";
            statsTitlePara.Range.Font.Bold = 1;
            statsTitlePara.Range.Font.Size = 12;
            statsTitlePara.Range.InsertParagraphAfter();

            Word.Paragraph statsPara1 = wordDoc.Paragraphs.Add();
            statsPara1.Range.Text = "• Количество мероприятий в период: " + totalEvents;
            statsPara1.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            statsPara1.Range.Font.Size = 11;
            statsPara1.Range.InsertParagraphAfter();

            Word.Paragraph statsPara2 = wordDoc.Paragraphs.Add();
            statsPara2.Range.Text = "• Количество учащихся: " + totalStudents;
            statsPara2.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            statsPara2.Range.Font.Size = 11;
            statsPara2.Range.InsertParagraphAfter();

            Word.Paragraph statsPara3 = wordDoc.Paragraphs.Add();
            statsPara3.Range.Text = "• Количество призовых мест: " + prizePlaces;
            statsPara3.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            statsPara3.Range.Font.Size = 11;
            statsPara3.Range.InsertParagraphAfter();
        }

        private void ExportStudentReportToWord(Word.Application wordApp, Word.Document wordDoc, StudentReportData data)
        {
            if (data.Student == null) return;

            string groupName = data.Student.Group?.group_name ?? "Не указана";
            Word.Paragraph studentInfoPara = wordDoc.Paragraphs.Add();
            studentInfoPara.Range.Text = "Курс: " + data.Student.course_number + " | Группа: " + groupName;
            studentInfoPara.Range.Font.Size = 11;
            studentInfoPara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            studentInfoPara.Range.InsertParagraphAfter();
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            if (data.Events.Any())
            {
                Word.Table olympiadTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    data.Events.Count + 1, 4);
                olympiadTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                olympiadTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                string[] headers = { "Мероприятие", "Дата", "Результат", "Уровень" };
                for (int i = 0; i < headers.Length; i++)
                {
                    olympiadTable.Cell(1, i + 1).Range.Text = headers[i];
                    olympiadTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    olympiadTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                int currentRow = 2;
                foreach (var participation in data.Events)
                {
                    olympiadTable.Cell(currentRow, 1).Range.Text = participation.Event?.event_name ?? "";
                    olympiadTable.Cell(currentRow, 2).Range.Text = participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "";
                    olympiadTable.Cell(currentRow, 3).Range.Text = participation.result ?? "";
                    olympiadTable.Cell(currentRow, 4).Range.Text = participation.Event?.event_level ?? "";
                    if (participation.result != null && (participation.result.Contains("1 место") ||
                        participation.result.Contains("2 место") ||
                        participation.result.Contains("3 место") ||
                        participation.result.Contains("Победитель")))
                    {
                        olympiadTable.Cell(currentRow, 3).Shading.BackgroundPatternColor = Word.WdColor.wdColorBrightGreen;
                    }
                    currentRow++;
                }
                olympiadTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            }
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph olympiadStatsTitle = wordDoc.Paragraphs.Add();
            olympiadStatsTitle.Range.Text = "УЧАСТИЕ В МЕРОПРИЯТИЯХ:";
            olympiadStatsTitle.Range.Font.Bold = 1;
            olympiadStatsTitle.Range.Font.Size = 12;
            olympiadStatsTitle.Range.InsertParagraphAfter();

            var prizeCount = data.Events.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));

            Word.Paragraph olympiadStatsPara1 = wordDoc.Paragraphs.Add();
            olympiadStatsPara1.Range.Text = "• Всего мероприятий: " + data.Events.Count;
            olympiadStatsPara1.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            olympiadStatsPara1.Range.InsertParagraphAfter();

            Word.Paragraph olympiadStatsPara2 = wordDoc.Paragraphs.Add();
            olympiadStatsPara2.Range.Text = "• Призовые места: " + prizeCount;
            olympiadStatsPara2.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            olympiadStatsPara2.Range.InsertParagraphAfter();
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph honorTitle = wordDoc.Paragraphs.Add();
            honorTitle.Range.Text = "ЗАНЕСЕНИЕ НА ДОСКУ ПОЧЕТА:";
            honorTitle.Range.Font.Bold = 1;
            honorTitle.Range.Font.Size = 12;
            honorTitle.Range.InsertParagraphAfter();

            if (data.HonorBoardEntries.Any())
            {
                Word.Table honorTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    data.HonorBoardEntries.Count + 1, 2);
                honorTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                honorTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                string[] honorHeaders = { "Дата занесения", "Основание" };
                for (int i = 0; i < honorHeaders.Length; i++)
                {
                    honorTable.Cell(1, i + 1).Range.Text = honorHeaders[i];
                    honorTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    honorTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                int currentRow = 2;
                foreach (var honor in data.HonorBoardEntries)
                {
                    honorTable.Cell(currentRow, 1).Range.Text = honor.placement_date.ToString("dd.MM.yyyy");
                    honorTable.Cell(currentRow, 2).Range.Text = "За успехи в учебной деятельности";
                    currentRow++;
                }
                honorTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            }
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph honorStatsTitle = wordDoc.Paragraphs.Add();
            honorStatsTitle.Range.Text = "ДОСКА ПОЧЕТА:";
            honorStatsTitle.Range.Font.Bold = 1;
            honorStatsTitle.Range.Font.Size = 12;
            honorStatsTitle.Range.InsertParagraphAfter();

            Word.Paragraph honorStatsPara = wordDoc.Paragraphs.Add();
            honorStatsPara.Range.Text = "• Всего записей: " + data.HonorBoardEntries.Count;
            honorStatsPara.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            honorStatsPara.Range.InsertParagraphAfter();
        }

        private void ExportGroupReportToWord(Word.Application wordApp, Word.Document wordDoc, GroupReportData data)
        {
            if (data.Group == null) return;

            Word.Paragraph groupInfoPara = wordDoc.Paragraphs.Add();
            groupInfoPara.Range.Text = "Всего студентов в группе: " + data.Students.Count;
            groupInfoPara.Range.Font.Size = 11;
            groupInfoPara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            groupInfoPara.Range.InsertParagraphAfter();
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            if (data.Participations.Any())
            {
                Word.Table olympiadTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    data.Participations.Count + 1, 4);
                olympiadTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                olympiadTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                string[] headers = { "Мероприятие", "Дата", "Учащийся", "Результат" };
                for (int i = 0; i < headers.Length; i++)
                {
                    olympiadTable.Cell(1, i + 1).Range.Text = headers[i];
                    olympiadTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    olympiadTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                int currentRow = 2;
                foreach (var participation in data.Participations)
                {
                    olympiadTable.Cell(currentRow, 1).Range.Text = participation.Event?.event_name ?? "";
                    olympiadTable.Cell(currentRow, 2).Range.Text = participation.Event?.event_date.ToString("dd.MM.yyyy") ?? "";
                    olympiadTable.Cell(currentRow, 3).Range.Text = $"{participation.Student?.last_name} {participation.Student?.first_name}".Trim();
                    olympiadTable.Cell(currentRow, 4).Range.Text = participation.result ?? "";
                    if (participation.result != null && (participation.result.Contains("1 место") ||
                        participation.result.Contains("2 место") ||
                        participation.result.Contains("3 место") ||
                        participation.result.Contains("Победитель")))
                    {
                        olympiadTable.Cell(currentRow, 4).Shading.BackgroundPatternColor = Word.WdColor.wdColorBrightGreen;
                    }
                    currentRow++;
                }
                olympiadTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            }
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph olympiadStatsTitle = wordDoc.Paragraphs.Add();
            olympiadStatsTitle.Range.Text = "УЧАСТИЕ В МЕРОПРИЯТИЯХ:";
            olympiadStatsTitle.Range.Font.Bold = 1;
            olympiadStatsTitle.Range.Font.Size = 12;
            olympiadStatsTitle.Range.InsertParagraphAfter();

            var totalEvents = data.Participations.Select(p => p.event_id).Distinct().Count();
            var activeStudents = data.Participations.Select(p => p.student_id).Distinct().Count();
            var prizePlaces = data.Participations.Count(p => p.result != null && (p.result.Contains("1 место") ||
                p.result.Contains("2 место") || p.result.Contains("3 место") || p.result.Contains("Победитель")));

            Word.Paragraph olympiadStatsPara1 = wordDoc.Paragraphs.Add();
            olympiadStatsPara1.Range.Text = "• Всего мероприятий: " + totalEvents;
            olympiadStatsPara1.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            olympiadStatsPara1.Range.InsertParagraphAfter();

            Word.Paragraph olympiadStatsPara2 = wordDoc.Paragraphs.Add();
            olympiadStatsPara2.Range.Text = "• Активных студентов: " + activeStudents;
            olympiadStatsPara2.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            olympiadStatsPara2.Range.InsertParagraphAfter();

            Word.Paragraph olympiadStatsPara3 = wordDoc.Paragraphs.Add();
            olympiadStatsPara3.Range.Text = "• Призовые места: " + prizePlaces;
            olympiadStatsPara3.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            olympiadStatsPara3.Range.InsertParagraphAfter();
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph honorTitle = wordDoc.Paragraphs.Add();
            honorTitle.Range.Text = "ЗАНЕСЕНИЕ НА ДОСКУ ПОЧЕТА:";
            honorTitle.Range.Font.Bold = 1;
            honorTitle.Range.Font.Size = 12;
            honorTitle.Range.InsertParagraphAfter();

            if (data.HonorBoardEntries.Any())
            {
                Word.Table honorTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    data.HonorBoardEntries.Count + 1, 2);
                honorTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                honorTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                string[] honorHeaders = { "Студент", "Дата занесения" };
                for (int i = 0; i < honorHeaders.Length; i++)
                {
                    honorTable.Cell(1, i + 1).Range.Text = honorHeaders[i];
                    honorTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    honorTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                int currentRow = 2;
                foreach (var honor in data.HonorBoardEntries)
                {
                    honorTable.Cell(currentRow, 1).Range.Text = $"{honor.Student?.last_name} {honor.Student?.first_name}".Trim();
                    honorTable.Cell(currentRow, 2).Range.Text = honor.placement_date.ToString("dd.MM.yyyy");
                    currentRow++;
                }
                honorTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            }
            wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

            Word.Paragraph honorStatsTitle = wordDoc.Paragraphs.Add();
            honorStatsTitle.Range.Text = "ДОСКА ПОЧЕТА:";
            honorStatsTitle.Range.Font.Bold = 1;
            honorStatsTitle.Range.Font.Size = 12;
            honorStatsTitle.Range.InsertParagraphAfter();

            Word.Paragraph honorStatsPara = wordDoc.Paragraphs.Add();
            honorStatsPara.Range.Text = "• Всего записей: " + data.HonorBoardEntries.Count;
            honorStatsPara.Format.LeftIndent = wordApp.CentimetersToPoints(0.5f);
            honorStatsPara.Range.InsertParagraphAfter();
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

    // Классы для хранения данных отчета
    public class StudentReportData
    {
        public Student Student { get; set; }
        public List<StudentEvent> Events { get; set; } = new List<StudentEvent>();
        public List<HonorBoard> HonorBoardEntries { get; set; } = new List<HonorBoard>();
    }

    public class GroupReportData
    {
        public Group Group { get; set; }
        public List<Student> Students { get; set; } = new List<Student>();
        public List<StudentEvent> Participations { get; set; } = new List<StudentEvent>();
        public List<HonorBoard> HonorBoardEntries { get; set; } = new List<HonorBoard>();
    }
}