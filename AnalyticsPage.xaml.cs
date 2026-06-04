using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Data.Entity;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using System.Windows.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace GenioStudentsApp
{
    public partial class AnalyticsPage : Page
    {
        private GenioStudentsEntities db = new GenioStudentsEntities();
        private DispatcherTimer timer;
        private Brush[] chartColors;
        private List<MonthData> currentMonthsData = new List<MonthData>();
        private List<RatingItem> currentRatingList = new List<RatingItem>();
        private List<SpecializationStat> currentSpecStats = new List<SpecializationStat>();
        private GroupStat currentActiveGroup = null;
        private bool isRefreshing = false;

        public AnalyticsPage()
        {
            InitializeComponent();
            InitializeColors();
            CurrentDateText.Text = DateTime.Now.ToString("dd.MM.yyyy");
            timer = new DispatcherTimer();
            timer.Interval = TimeSpan.FromMinutes(5);
            timer.Tick += Timer_Tick;

            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private async void OnThemeChanged(object sender, bool isDarkTheme)
        {
            if (isRefreshing) return;
            isRefreshing = true;

            try
            {
                await Dispatcher.InvokeAsync(async () =>
                {
                    if (RatingDataGrid != null)
                    {
                        var itemsSource = RatingDataGrid.ItemsSource;
                        RatingDataGrid.ItemsSource = null;
                        RatingDataGrid.ItemsSource = itemsSource;
                    }

                    if (currentMonthsData.Any())
                        await BuildBarChartAsync();
                    if (currentSpecStats.Any())
                        await LoadSpecializationStatsAsync();
                });
            }
            finally
            {
                isRefreshing = false;
            }
        }

        private void InitializeColors()
        {
            chartColors = new Brush[]
            {
                new SolidColorBrush(Color.FromRgb(97, 85, 245)),   // Фиолетовый
                new SolidColorBrush(Color.FromRgb(150, 120, 220)), // Лавандовый
                new SolidColorBrush(Color.FromRgb(240, 130, 140)), // Лососевый
                new SolidColorBrush(Color.FromRgb(100, 190, 190)), // Бирюзовый
                new SolidColorBrush(Color.FromRgb(255, 170, 130)), // Персиковый
                new SolidColorBrush(Color.FromRgb(90, 160, 200)),  // Небесный
                new SolidColorBrush(Color.FromRgb(200, 110, 150)), // Ягодный
                new SolidColorBrush(Color.FromRgb(140, 200, 100)), // Салатовый
                new SolidColorBrush(Color.FromRgb(110, 150, 210)), // Васильковый
                new SolidColorBrush(Color.FromRgb(230, 180, 120)), // Абрикосовый
                new SolidColorBrush(Color.FromRgb(160, 180, 160)), // Серо-зеленый
            };
        }

        private void Page_Loaded(object sender, RoutedEventArgs e)
        {
            _ = LoadAnalyticsDataAsync();
            timer.Start();
        }

        private void Timer_Tick(object sender, EventArgs e) => _ = LoadAnalyticsDataAsync();

        private async Task LoadAnalyticsDataAsync()
        {
            try
            {
                await LoadEventAnalyticsAsync();
                await LoadRatingTableAsync();
                await LoadSpecializationStatsAsync();
                await LoadActiveGroupAsync();
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки аналитики: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                });
            }
        }

        private async Task LoadEventAnalyticsAsync()
        {
            try
            {
                var currentDate = DateTime.Now;
                var firstDayOfMonth = new DateTime(currentDate.Year, currentDate.Month, 1);
                var lastDayOfMonth = firstDayOfMonth.AddMonths(1).AddDays(-1);
                var eventsThisMonth = await db.Events
                    .Where(o => o.event_date >= firstDayOfMonth && o.event_date <= lastDayOfMonth)
                    .CountAsync();

                await Dispatcher.InvokeAsync(() => EventCountText.Text = eventsThisMonth.ToString());
                await BuildBarChartAsync();
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки статистики мероприятий: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    EventCountText.Text = "0";
                });
            }
        }

        private async Task BuildBarChartAsync()
        {
            try
            {
                var currentDate = DateTime.Now;
                var monthsData = new List<MonthData>();

                for (int i = 3; i >= 0; i--)
                {
                    var monthDate = currentDate.AddMonths(-i);
                    var firstDayOfMonth = new DateTime(monthDate.Year, monthDate.Month, 1);
                    var lastDayOfMonth = firstDayOfMonth.AddMonths(1).AddDays(-1);
                    var count = await db.Events
                        .Where(o => o.event_date >= firstDayOfMonth && o.event_date <= lastDayOfMonth)
                        .CountAsync();

                    monthsData.Add(new MonthData
                    {
                        MonthName = monthDate.ToString("MMM", System.Globalization.CultureInfo.GetCultureInfo("ru-RU")).ToUpper(),
                        MonthNumber = monthDate.Month,
                        Year = monthDate.Year,
                        EventCount = count
                    });
                }

                currentMonthsData = monthsData;

                await Dispatcher.InvokeAsync(() =>
                {
                    BarChartGrid.Children.Clear();
                    MonthLegendPanel.Children.Clear();

                    int maxCount = currentMonthsData.Max(m => m.EventCount);
                    if (maxCount == 0) maxCount = 1;
                    double columnWidth = 28;
                    double spacing = 35;
                    double startX = 0;
                    double maxHeight = 110;

                    var textColor = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(44, 44, 44));
                    var legendTextColor = ThemeManager.Instance.IsDarkTheme ? new SolidColorBrush(Color.FromArgb(255, 180, 180, 180)) : new SolidColorBrush(Color.FromRgb(100, 100, 100));

                    for (int i = 0; i < currentMonthsData.Count; i++)
                    {
                        var month = currentMonthsData[i];
                        var columnContainer = new StackPanel
                        {
                            Width = columnWidth,
                            VerticalAlignment = System.Windows.VerticalAlignment.Bottom,
                            Margin = new System.Windows.Thickness(startX + i * (columnWidth + spacing), 0, 0, 0),
                            HorizontalAlignment = System.Windows.HorizontalAlignment.Left
                        };
                        double normalizedHeight = (double)month.EventCount / maxCount * maxHeight;
                        if (normalizedHeight < 8 && month.EventCount > 0) normalizedHeight = 8;

                        var countText = new TextBlock
                        {
                            Text = month.EventCount.ToString(),
                            Foreground = textColor,
                            FontSize = 11,
                            FontWeight = FontWeights.Bold,
                            HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                            Margin = new System.Windows.Thickness(0, 0, 0, 6)
                        };

                        var originalColor = chartColors[i % chartColors.Length];
                        var hoverColor = new SolidColorBrush(Color.FromRgb(80, 69, 213));

                        var column = new Border
                        {
                            Height = normalizedHeight,
                            Width = columnWidth,
                            Background = originalColor,
                            CornerRadius = new CornerRadius(4, 4, 0, 0),
                            Cursor = Cursors.Hand,
                            Tag = originalColor, // Сохраняем исходный цвет
                            ToolTip = month.MonthName + ": " + month.EventCount + " мероприятий"
                        };

                        // ИСПРАВЛЕНО: Правильное сохранение исходного цвета
                        int capturedIndex = i;
                        column.MouseEnter += (s, ev) =>
                        {
                            var border = s as Border;
                            if (border != null)
                                border.Background = hoverColor;
                        };
                        column.MouseLeave += (s, ev) =>
                        {
                            var border = s as Border;
                            if (border != null)
                                border.Background = chartColors[capturedIndex % chartColors.Length];
                        };

                        columnContainer.Children.Add(countText);
                        columnContainer.Children.Add(column);
                        BarChartGrid.Children.Add(columnContainer);

                        var legendItem = new StackPanel
                        {
                            Orientation = System.Windows.Controls.Orientation.Horizontal,
                            Margin = new System.Windows.Thickness(0, 0, 25, 0),
                            VerticalAlignment = System.Windows.VerticalAlignment.Center
                        };

                        var colorBox = new Border
                        {
                            Width = 12,
                            Height = 12,
                            Background = chartColors[i % chartColors.Length],
                            Margin = new System.Windows.Thickness(0, 0, 6, 0),
                            CornerRadius = new CornerRadius(2)
                        };

                        var monthText = new TextBlock
                        {
                            Text = month.MonthName,
                            Foreground = legendTextColor,
                            FontSize = 11,
                            FontWeight = FontWeights.SemiBold
                        };

                        legendItem.Children.Add(colorBox);
                        legendItem.Children.Add(monthText);
                        MonthLegendPanel.Children.Add(legendItem);
                    }
                });
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка построения графика: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                });
            }
        }

        private async Task LoadRatingTableAsync()
        {
            try
            {
                var students = await db.Students
                    .Include(s => s.StudentEvents)
                    .Include(s => s.Group)
                    .Select(s => new
                    {
                        s.student_id,
                        FullName = s.last_name + " " + s.first_name + (s.middle_name != null ? " " + s.middle_name : ""),
                        EventCount = s.StudentEvents.Count(),
                        WinsCount = s.StudentEvents.Count(se => se.result.Contains("1 место") ||
                                       se.result.Contains("2 место") ||
                                       se.result.Contains("3 место") ||
                                       se.result.Contains("Победитель")),
                        s.course_number,
                        GroupName = s.Group.group_name
                    })
                    .Where(s => s.EventCount > 0)
                    .OrderByDescending(s => s.EventCount)
                    .ThenByDescending(s => s.WinsCount)
                    .ThenBy(s => s.FullName)
                    .Take(10)
                    .ToListAsync();

                var ratingList = new List<RatingItem>();
                int position = 1;
                foreach (var student in students)
                {
                    ratingList.Add(new RatingItem
                    {
                        Position = position++,
                        FullName = student.FullName,
                        EventCount = student.EventCount,
                        WinsCount = student.WinsCount,
                        Course = student.course_number,
                        Group = student.GroupName
                    });
                }

                currentRatingList = ratingList;

                await Dispatcher.InvokeAsync(() =>
                {
                    RatingDataGrid.ItemsSource = null;
                    RatingDataGrid.ItemsSource = currentRatingList;

                    if (!currentRatingList.Any())
                    {
                        currentRatingList.Add(new RatingItem { Position = 1, FullName = "Нет данных", EventCount = 0, WinsCount = 0, Course = 0, Group = "" });
                        RatingDataGrid.ItemsSource = null;
                        RatingDataGrid.ItemsSource = currentRatingList;
                    }
                });
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки рейтинговой таблицы: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                });
            }
        }

        private async Task LoadSpecializationStatsAsync()
        {
            try
            {
                var rawStats = await Task.Run(() => db.usp_Analytics_GetSpecializationStats().ToList());

                var specStats = new List<SpecializationStat>();

                await Dispatcher.InvokeAsync(() =>
                {
                    PieChartCanvas.Children.Clear();
                    SpecializationLegend.Children.Clear();
                });

                if (!rawStats.Any())
                {
                    await Dispatcher.InvokeAsync(() =>
                    {
                        var noDataText = new TextBlock
                        {
                            Text = "Нет данных",
                            Foreground = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(44, 44, 44)),
                            FontSize = 16,
                            FontWeight = FontWeights.Bold,
                            HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                            VerticalAlignment = System.Windows.VerticalAlignment.Center
                        };
                        Canvas.SetLeft(noDataText, 100);
                        Canvas.SetTop(noDataText, 130);
                        PieChartCanvas.Children.Add(noDataText);
                    });
                    return;
                }

                // Преобразуем результаты процедуры в список статистики
                int index = 0;
                foreach (var stat in rawStats)
                {
                    int eventCount = stat.EventsCount ?? 0;
                    int studentCount = stat.StudentsCount ?? 0;

                    if (eventCount > 0)
                    {
                        specStats.Add(new SpecializationStat
                        {
                            Specialization = stat.SpecializationName ?? "Неизвестно",
                            StudentCount = studentCount,
                            EventCount = eventCount,
                            Color = chartColors[index % chartColors.Length]
                        });
                        index++;
                    }
                }

                // Если после фильтрации нет данных
                if (!specStats.Any())
                {
                    await Dispatcher.InvokeAsync(() =>
                    {
                        var noDataText = new TextBlock
                        {
                            Text = "Нет данных",
                            Foreground = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(44, 44, 44)),
                            FontSize = 16,
                            FontWeight = FontWeights.Bold,
                            HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                            VerticalAlignment = System.Windows.VerticalAlignment.Center
                        };
                        Canvas.SetLeft(noDataText, 100);
                        Canvas.SetTop(noDataText, 130);
                        PieChartCanvas.Children.Add(noDataText);
                    });
                    return;
                }

                currentSpecStats = specStats;
                double total = currentSpecStats.Sum(s => s.EventCount);
                double startAngle = 0;
                double centerX = 150;
                double centerY = 150;
                double radius = 100;

                var pieStrokeColor = ThemeManager.Instance.IsDarkTheme ? new SolidColorBrush(Color.FromRgb(48, 48, 48)) : new SolidColorBrush(Color.FromRgb(200, 200, 200));
                var centerTextColor = ThemeManager.Instance.IsDarkTheme ? Brushes.LightGray : new SolidColorBrush(Color.FromRgb(100, 100, 100));
                var centerCountColor = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(44, 44, 44));

                for (int i = 0; i < currentSpecStats.Count; i++)
                {
                    var stat = currentSpecStats[i];
                    double percentage = (double)stat.EventCount / total;
                    double sweepAngle = percentage * 360;

                    var path = CreatePieSlice(centerX, centerY, radius, startAngle, sweepAngle);
                    path.Fill = chartColors[i % chartColors.Length];
                    path.Stroke = pieStrokeColor;
                    path.StrokeThickness = 2;
                    path.Cursor = Cursors.Hand;

                    path.MouseEnter += (s, ev) => path.Opacity = 0.85;
                    path.MouseLeave += (s, ev) => path.Opacity = 1.0;
                    path.ToolTip = stat.Specialization + "\nУчастий: " + stat.EventCount + " (" + percentage.ToString("P1") + ")";

                    int capturedIndex = i;
                    path.MouseLeftButtonDown += (s, ev) =>
                    {
                        var clickedStat = currentSpecStats[capturedIndex];
                        CustomMessageBox.Show(clickedStat.Specialization + "\nУчащихся: " + clickedStat.StudentCount + "\nУчастий в мероприятиях: " + clickedStat.EventCount,
                            "Статистика специальности");
                    };

                    await Dispatcher.InvokeAsync(() =>
                    {
                        PieChartCanvas.Children.Add(path);
                        var legendItem = CreateLegendItem(stat.Specialization, stat.EventCount, stat.StudentCount, percentage, chartColors[i % chartColors.Length]);
                        SpecializationLegend.Children.Add(legendItem);
                    });

                    startAngle += sweepAngle;
                }

                await Dispatcher.InvokeAsync(() =>
                {
                    var centerText = new StackPanel
                    {
                        Orientation = System.Windows.Controls.Orientation.Vertical,
                        HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                        VerticalAlignment = System.Windows.VerticalAlignment.Center,
                        Width = 120,
                        Height = 50
                    };
                    var totalText = new TextBlock { Text = "Всего", Foreground = centerTextColor, FontSize = 13, FontWeight = FontWeights.SemiBold, TextAlignment = TextAlignment.Center, HorizontalAlignment = System.Windows.HorizontalAlignment.Center };
                    var countText = new TextBlock { Text = total.ToString(), Foreground = centerCountColor, FontSize = 22, FontWeight = FontWeights.Bold, TextAlignment = TextAlignment.Center, HorizontalAlignment = System.Windows.HorizontalAlignment.Center };
                    centerText.Children.Add(totalText);
                    centerText.Children.Add(countText);
                    Canvas.SetLeft(centerText, centerX - 60);
                    Canvas.SetTop(centerText, centerY - 25);
                    PieChartCanvas.Children.Add(centerText);
                });
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки статистики специальностей: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                });
            }
        }

        private StackPanel CreateLegendItem(string specializationName, int count, int studentCount, double percentage, Brush color)
        {
            var legendTextColor = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(44, 44, 44));
            var circleStroke = ThemeManager.Instance.IsDarkTheme ? Brushes.White : new SolidColorBrush(Color.FromRgb(100, 100, 100));

            var legendItem = new StackPanel
            {
                Orientation = System.Windows.Controls.Orientation.Horizontal,
                Margin = new System.Windows.Thickness(0, 6, 0, 6),
                VerticalAlignment = System.Windows.VerticalAlignment.Center,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Left,
                ToolTip = specializationName + ": " + count + " участ. (" + percentage.ToString("P1") + ")"
            };
            var circle = new Ellipse { Width = 14, Height = 14, Fill = color, Margin = new System.Windows.Thickness(0, 0, 10, 0), Stroke = circleStroke, StrokeThickness = 1.5, VerticalAlignment = System.Windows.VerticalAlignment.Center };
            var text = new TextBlock
            {
                Text = GetShortSpecializationName(specializationName) + ": " + count + " (" + percentage.ToString("P1") + ")",
                Foreground = legendTextColor,
                FontSize = 11,
                FontWeight = FontWeights.Normal,
                TextWrapping = TextWrapping.Wrap,
                TextAlignment = TextAlignment.Left,
                VerticalAlignment = System.Windows.VerticalAlignment.Center,
                MaxWidth = 280
            };
            legendItem.Children.Add(circle);
            legendItem.Children.Add(text);
            return legendItem;
        }

        private async Task LoadActiveGroupAsync()
        {
            try
            {
                var activeGroup = await db.Students
                    .Include(s => s.Group)
                    .GroupBy(s => s.Group.group_name)
                    .Select(g => new { GroupName = g.Key, StudentCount = g.Count() })
                    .OrderByDescending(g => g.StudentCount)
                    .FirstOrDefaultAsync();

                await Dispatcher.InvokeAsync(() =>
                {
                    if (activeGroup != null)
                    {
                        ActiveGroupText.Text = activeGroup.GroupName;
                        currentActiveGroup = new GroupStat { GroupName = activeGroup.GroupName, StudentCount = activeGroup.StudentCount };
                    }
                    else
                    {
                        ActiveGroupText.Text = "Нет данных";
                    }
                });
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки активной группы: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    ActiveGroupText.Text = "Ошибка";
                });
            }
        }

        private System.Windows.Shapes.Path CreatePieSlice(double centerX, double centerY, double radius, double startAngle, double sweepAngle)
        {
            var path = new System.Windows.Shapes.Path();
            var geometry = new PathGeometry();
            var figure = new PathFigure { StartPoint = new Point(centerX, centerY) };
            double startRadians = (startAngle - 90) * Math.PI / 180;
            var startPoint = new Point(centerX + radius * Math.Cos(startRadians), centerY + radius * Math.Sin(startRadians));
            figure.Segments.Add(new LineSegment(startPoint, true));
            double endRadians = (startAngle + sweepAngle - 90) * Math.PI / 180;
            var endPoint = new Point(centerX + radius * Math.Cos(endRadians), centerY + radius * Math.Sin(endRadians));
            var arcSegment = new ArcSegment(endPoint, new System.Windows.Size(radius, radius), 0, sweepAngle > 180, SweepDirection.Clockwise, true);
            figure.Segments.Add(arcSegment);
            figure.Segments.Add(new LineSegment(new Point(centerX, centerY), true));
            geometry.Figures.Add(figure);
            path.Data = geometry;
            return path;
        }

        private string GetShortSpecializationName(string fullName)
        {
            if (string.IsNullOrEmpty(fullName)) return "Спец.";
            if (fullName.Length > 30)
            {
                if (fullName.Contains("Бухгалтерский учет")) return "Бух. учет";
                if (fullName.Contains("Программное обеспечение")) return "ПОИТ";
                if (fullName.Contains("Розничные услуги")) return "Розн. услуги";
                if (fullName.Contains("Планово-экономическая")) return "План.-экон.";
                if (fullName.Contains("Банковское дело")) return "Банк. дело";
                if (fullName.Contains("Торговая деятельность")) return "Торговая деят.";
                if (fullName.Contains("Логистическая")) return "Логистика";
                return fullName.Length > 25 ? fullName.Substring(0, 25) + "..." : fullName;
            }
            return fullName;
        }

        private void AllEventsLink_MouseLeftButtonDown(object sender, MouseButtonEventArgs e) => (Window.GetWindow(this) as MainWindow)?.LoadPage("Olympiads");
        private void AllStudentsLink_MouseLeftButtonDown(object sender, MouseButtonEventArgs e) => (Window.GetWindow(this) as MainWindow)?.LoadPage("Students");

        private string RenderElementToPngImage(UIElement element, int width, int height)
        {
            if (element is FrameworkElement fe)
            {
                fe.Width = width;
                fe.Height = height;
                fe.Measure(new System.Windows.Size(width, height));
                fe.Arrange(new System.Windows.Rect(0, 0, width, height));
                fe.UpdateLayout();
            }
            var renderBitmap = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
            var visualBrush = new VisualBrush(element);
            var drawingVisual = new DrawingVisual();
            using (var drawingContext = drawingVisual.RenderOpen())
            {
                drawingContext.DrawRectangle(Brushes.White, null, new System.Windows.Rect(0, 0, width, height));
                drawingContext.DrawRectangle(visualBrush, null, new System.Windows.Rect(0, 0, width, height));
            }
            renderBitmap.Render(drawingVisual);
            string tempPath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "chart_" + Guid.NewGuid().ToString() + ".png");
            using (var stream = new FileStream(tempPath, FileMode.Create))
            {
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(renderBitmap));
                encoder.Save(stream);
            }
            return tempPath;
        }

        private Grid CreateBarChartForExport(List<MonthData> data)
        {
            var grid = new Grid
            {
                Width = 600,
                Height = 300,
                Background = Brushes.White
            };
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var yAxis = new StackPanel
            {
                Orientation = System.Windows.Controls.Orientation.Vertical,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Right,
                Margin = new System.Windows.Thickness(0, 0, 10, 0),
                Width = 40
            };
            int maxCount = data.Max(m => m.EventCount);
            if (maxCount == 0) maxCount = 1;
            for (int i = 0; i <= 5; i++)
            {
                var label = new TextBlock
                {
                    Text = ((maxCount / 5) * i).ToString(),
                    Foreground = Brushes.Gray,
                    FontSize = 9,
                    Margin = new System.Windows.Thickness(0, 2, 0, 2),
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Right
                };
                yAxis.Children.Add(label);
            }
            Grid.SetColumn(yAxis, 0);
            Grid.SetRow(yAxis, 0);
            grid.Children.Add(yAxis);
            var chartPanel = new StackPanel
            {
                Orientation = System.Windows.Controls.Orientation.Horizontal,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Left,
                VerticalAlignment = System.Windows.VerticalAlignment.Bottom,
                Margin = new System.Windows.Thickness(10, 0, 0, 30),
                Width = 500
            };
            double maxHeight = 200;
            double columnWidth = 50;
            double spacing = 15;
            for (int i = 0; i < data.Count; i++)
            {
                var month = data[i];
                var columnContainer = new StackPanel
                {
                    Width = columnWidth,
                    VerticalAlignment = System.Windows.VerticalAlignment.Bottom,
                    Margin = new System.Windows.Thickness(i * (columnWidth + spacing), 0, 0, 0)
                };
                double normalizedHeight = (double)month.EventCount / maxCount * maxHeight;
                if (normalizedHeight < 10 && month.EventCount > 0) normalizedHeight = 10;
                var countText = new TextBlock
                {
                    Text = month.EventCount.ToString(),
                    Foreground = Brushes.Black,
                    FontSize = 10,
                    FontWeight = FontWeights.Bold,
                    HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                    Margin = new System.Windows.Thickness(0, 0, 0, 4)
                };
                var column = new Border
                {
                    Height = normalizedHeight,
                    Width = columnWidth,
                    Background = chartColors[i % chartColors.Length],
                    CornerRadius = new CornerRadius(3, 3, 0, 0),
                    BorderBrush = Brushes.Black,
                    BorderThickness = new System.Windows.Thickness(1)
                };
                columnContainer.Children.Add(countText);
                columnContainer.Children.Add(column);
                chartPanel.Children.Add(columnContainer);
            }
            Grid.SetColumn(chartPanel, 1);
            Grid.SetRow(chartPanel, 0);
            grid.Children.Add(chartPanel);
            var legendPanel = new StackPanel
            {
                Orientation = System.Windows.Controls.Orientation.Horizontal,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                Margin = new System.Windows.Thickness(0, 5, 0, 0)
            };
            Grid.SetColumn(legendPanel, 1);
            Grid.SetRow(legendPanel, 1);
            for (int i = 0; i < data.Count; i++)
            {
                var legendItem = new StackPanel
                {
                    Orientation = System.Windows.Controls.Orientation.Horizontal,
                    Margin = new System.Windows.Thickness(0, 0, 20, 0)
                };
                var colorBox = new Border
                {
                    Width = 16,
                    Height = 16,
                    Background = chartColors[i % chartColors.Length],
                    Margin = new System.Windows.Thickness(0, 0, 5, 0),
                    CornerRadius = new CornerRadius(2),
                    BorderBrush = Brushes.Black,
                    BorderThickness = new System.Windows.Thickness(1)
                };
                var monthText = new TextBlock
                {
                    Text = data[i].MonthName,
                    Foreground = Brushes.Black,
                    FontSize = 10,
                    VerticalAlignment = System.Windows.VerticalAlignment.Center
                };
                legendItem.Children.Add(colorBox);
                legendItem.Children.Add(monthText);
                legendPanel.Children.Add(legendItem);
            }
            grid.Children.Add(legendPanel);
            return grid;
        }

        private Canvas CreatePieChartForExport(List<SpecializationStat> data)
        {
            var canvas = new Canvas
            {
                Width = 500,
                Height = 500,
                Background = Brushes.White
            };
            if (!data.Any()) return canvas;
            double total = data.Sum(s => s.EventCount);
            double startAngle = 0;
            double centerX = 250;
            double centerY = 250;
            double radius = 160;
            for (int i = 0; i < data.Count; i++)
            {
                var stat = data[i];
                double percentage = (double)stat.EventCount / total;
                double sweepAngle = percentage * 360;
                var path = CreatePieSlice(centerX, centerY, radius, startAngle, sweepAngle);
                path.Fill = chartColors[i % chartColors.Length];
                path.Stroke = Brushes.Black;
                path.StrokeThickness = 2;
                canvas.Children.Add(path);
                startAngle += sweepAngle;
            }
            var centerText = new StackPanel
            {
                Orientation = System.Windows.Controls.Orientation.Vertical,
                HorizontalAlignment = System.Windows.HorizontalAlignment.Center,
                VerticalAlignment = System.Windows.VerticalAlignment.Center
            };
            centerText.Children.Add(new TextBlock
            {
                Text = "Всего",
                Foreground = Brushes.Black,
                FontSize = 14,
                FontWeight = FontWeights.SemiBold,
                TextAlignment = TextAlignment.Center
            });
            centerText.Children.Add(new TextBlock
            {
                Text = total.ToString(),
                Foreground = Brushes.Black,
                FontSize = 24,
                FontWeight = FontWeights.Bold,
                TextAlignment = TextAlignment.Center
            });
            Canvas.SetLeft(centerText, centerX - 50);
            Canvas.SetTop(centerText, centerY - 30);
            canvas.Children.Add(centerText);
            return canvas;
        }

        private void ExportRatingTable_Click(object sender, RoutedEventArgs e) => ExportRatingTableToWordDialog();
        private void ExportSpecializationChart_Click(object sender, RoutedEventArgs e) => ExportWithChart("Специальности", CreatePieChartForExport(currentSpecStats), ExportSpecializationChartToWord);

        private void ExportWithChart(string reportName, UIElement chartElement, Action<string, UIElement> exportAction)
        {
            try
            {
                SaveFileDialog dialog = new SaveFileDialog
                {
                    Filter = "Word документы (*.docx)|*.docx",
                    FileName = "Аналитика_" + reportName + "_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".docx",
                    DefaultExt = ".docx"
                };
                if (dialog.ShowDialog() == true)
                {
                    exportAction(dialog.FileName, chartElement);
                    CustomMessageBox.Show(reportName + " экспортированы в Word с графиком!", "Успех", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка экспорта: " + ex.Message, "Ошибка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ExportRatingTableToWordDialog()
        {
            try
            {
                SaveFileDialog dialog = new SaveFileDialog
                {
                    Filter = "Word документы (*.docx)|*.docx",
                    FileName = "Аналитика_Рейтинг_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".docx",
                    DefaultExt = ".docx"
                };
                if (dialog.ShowDialog() == true)
                {
                    ExportRatingTableToWord(dialog.FileName);
                    CustomMessageBox.Show("Таблица экспортирована в Word!", "Успех", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка экспорта: " + ex.Message, "Ошибка", CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private void ExportSpecializationChartToWord(string filePath, UIElement chartElement)
        {
            Word.Application wordApp = null;
            Word.Document wordDoc = null;
            string tempImagePath = null;
            try
            {
                wordApp = new Word.Application { Visible = false };
                wordDoc = wordApp.Documents.Add();
                wordDoc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.RightMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.TopMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(2.5f);

                Word.Paragraph titlePara = wordDoc.Paragraphs.Add();
                titlePara.Range.Text = "Частное учреждение образования";
                titlePara.Range.Font.Size = 14;
                titlePara.Range.Font.Bold = 0;
                titlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara.Range.InsertParagraphAfter();

                Word.Paragraph titlePara2 = wordDoc.Paragraphs.Add();
                titlePara2.Range.Text = "«Колледж бизнеса и права»";
                titlePara2.Range.Font.Size = 14;
                titlePara2.Range.Font.Bold = 0;
                titlePara2.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara2.Range.InsertParagraphAfter();
                titlePara2.Range.InsertParagraphAfter();

                Word.Paragraph titlePara3 = wordDoc.Paragraphs.Add();
                titlePara3.Range.Text = "Отчет";
                titlePara3.Range.Font.Size = 14;
                titlePara3.Range.Font.Bold = 1;
                titlePara3.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara3.Range.InsertParagraphAfter();

                Word.Paragraph titlePara4 = wordDoc.Paragraphs.Add();
                titlePara4.Range.Text = "Сводный по специальностям";
                titlePara4.Range.Font.Size = 14;
                titlePara4.Range.Font.Bold = 1;
                titlePara4.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara4.Range.InsertParagraphAfter();

                Word.Paragraph datePara = wordDoc.Paragraphs.Add();
                datePara.Range.Text = DateTime.Now.ToString("dd.MM.yyyy HH:mm");
                datePara.Range.Font.Size = 11;
                titlePara4.Range.Font.Bold = 0;
                datePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                datePara.Range.InsertParagraphAfter();
                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                // Вставка графика
                tempImagePath = RenderElementToPngImage(chartElement, 500, 500);
                Word.Paragraph lastPara = wordDoc.Paragraphs.Last;
                lastPara.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                wordDoc.InlineShapes.AddPicture(tempImagePath, false, true, lastPara.Range);

                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                // Заголовок ЛЕГЕНДА ЦВЕТОВ
                Word.Paragraph legendTitlePara = wordDoc.Paragraphs.Add();
                legendTitlePara.Range.Text = "ЛЕГЕНДА ЦВЕТОВ";
                legendTitlePara.Range.Font.Bold = 0;
                legendTitlePara.Range.Font.Size = 14;
                legendTitlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                legendTitlePara.Range.InsertParagraphAfter();

                // ТАБЛИЦА Цвет | Специальность | Участий | Учащихся
                Word.Table legendTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    currentSpecStats.Count + 1, 4);

                legendTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                legendTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                // Конвертируем RGB в цвет Word
                var headerColor = Color.FromRgb(230, 230, 250);
                int headerColorValue = (headerColor.B << 16) | (headerColor.G << 8) | headerColor.R;

                // Шапка таблицы
                string[] headers = { "Цвет", "Специальность", "Участий", "Учащихся" };
                for (int i = 0; i < headers.Length; i++)
                {
                    legendTable.Cell(1, i + 1).Range.Text = headers[i];
                    legendTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    legendTable.Cell(1, i + 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    legendTable.Cell(1, i + 1).Shading.BackgroundPatternColor = (Word.WdColor)headerColorValue;
                }

                // Заполнение строк данными
                for (int i = 0; i < currentSpecStats.Count; i++)
                {
                    var stat = currentSpecStats[i];
                    var color = chartColors[i % chartColors.Length];
                    var solidColor = color as SolidColorBrush;

                    // Столбец "Цвет" - квадрат ■
                    legendTable.Cell(i + 2, 1).Range.Text = "■";
                    legendTable.Cell(i + 2, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    legendTable.Cell(i + 2, 1).Range.Font.Size = 16;
                    if (solidColor != null)
                    {
                        int colorValue = (solidColor.Color.B << 16) | (solidColor.Color.G << 8) | solidColor.Color.R;
                        legendTable.Cell(i + 2, 1).Range.Font.Color = (Word.WdColor)colorValue;
                    }

                    // Столбец "Специальность"
                    legendTable.Cell(i + 2, 2).Range.Text = stat.Specialization;
                    legendTable.Cell(i + 2, 2).Range.Font.Size = 10;

                    // Столбец "Участий"
                    legendTable.Cell(i + 2, 3).Range.Text = stat.EventCount.ToString();
                    legendTable.Cell(i + 2, 3).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    // Столбец "Учащихся"
                    legendTable.Cell(i + 2, 4).Range.Text = stat.StudentCount.ToString();
                    legendTable.Cell(i + 2, 4).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }

                legendTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);

                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();
                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                Word.Paragraph signaturePara = wordDoc.Paragraphs.Add();
                signaturePara.Range.Text = "Методист" + new string('\t', 8) + "Е.П. Войтик";
                signaturePara.Range.Font.Size = 14;
                signaturePara.Range.Font.Bold = 0;
                signaturePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                signaturePara.Range.InsertParagraphAfter();

                object fileName = filePath;
                wordDoc.SaveAs2(ref fileName);
                wordDoc.Close();
                wordApp.Quit();
            }
            finally
            {
                if (!string.IsNullOrEmpty(tempImagePath) && File.Exists(tempImagePath))
                    File.Delete(tempImagePath);
                if (wordDoc != null) { try { wordDoc.Close(false); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc); } catch { } }
                if (wordApp != null) { try { wordApp.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp); } catch { } }
            }
        }
        private void ExportRatingTableToWord(string filePath)
        {
            Word.Application wordApp = null;
            Word.Document wordDoc = null;
            try
            {
                wordApp = new Word.Application { Visible = false };
                wordDoc = wordApp.Documents.Add();
                wordDoc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.RightMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.TopMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(2.5f);

                // ШАПКА как в документе
                Word.Paragraph titlePara = wordDoc.Paragraphs.Add();
                titlePara.Range.Text = "Частное учреждение образования";
                titlePara.Range.Font.Size = 14;
                titlePara.Range.Font.Bold = 0;
                titlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara.Range.InsertParagraphAfter();

                Word.Paragraph titlePara2 = wordDoc.Paragraphs.Add();
                titlePara2.Range.Text = "«Колледж бизнеса и права»";
                titlePara2.Range.Font.Size = 14;
                titlePara2.Range.Font.Bold = 0;
                titlePara2.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara2.Range.InsertParagraphAfter();
                titlePara2.Range.InsertParagraphAfter();

                // Заголовок таблицы
                Word.Paragraph ratingTitle = wordDoc.Paragraphs.Add();
                ratingTitle.Range.Text = "РЕЙТИНГОВАЯ ТАБЛИЦА";
                ratingTitle.Range.Font.Size = 16;
                ratingTitle.Range.Font.Bold = 1;
                ratingTitle.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                ratingTitle.Range.InsertParagraphAfter();

                Word.Paragraph datePara = wordDoc.Paragraphs.Add();
                datePara.Range.Text = DateTime.Now.ToString("dd.MM.yyyy HH:mm");
                datePara.Range.Font.Size = 11;
                datePara.Range.Font.Bold = 0;
                datePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                datePara.Range.InsertParagraphAfter();
                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                // Таблица (6 колонок как в документе)
                Word.Table ratingTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    currentRatingList.Count + 1, 6);

                ratingTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                ratingTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;

                // Заголовки таблицы (как в документе)
                string[] headers = { "№", "ФИО", "Мероприятий", "Побед", "Курс", "Группа" };
                for (int i = 0; i < headers.Length; i++)
                {
                    ratingTable.Cell(1, i + 1).Range.Text = headers[i];
                    ratingTable.Cell(1, i + 1).Range.Font.Bold = 1;
                    ratingTable.Cell(1, i + 1).Range.Font.Size = 12;
                    ratingTable.Cell(1, i + 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    ratingTable.Cell(1, i + 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                // Заполнение данными
                for (int i = 0; i < currentRatingList.Count; i++)
                {
                    var item = currentRatingList[i];

                    ratingTable.Cell(i + 2, 1).Range.Text = item.Position.ToString();
                    ratingTable.Cell(i + 2, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    ratingTable.Cell(i + 2, 2).Range.Text = item.FullName;

                    ratingTable.Cell(i + 2, 3).Range.Text = item.EventCount.ToString();
                    ratingTable.Cell(i + 2, 3).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    ratingTable.Cell(i + 2, 4).Range.Text = item.WinsCount.ToString();
                    ratingTable.Cell(i + 2, 4).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    ratingTable.Cell(i + 2, 5).Range.Text = item.Course.ToString();
                    ratingTable.Cell(i + 2, 5).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    ratingTable.Cell(i + 2, 6).Range.Text = item.Group;
                    ratingTable.Cell(i + 2, 6).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }

                ratingTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);

                // Подпись как в документе
                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();
                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                Word.Paragraph signaturePara = wordDoc.Paragraphs.Add();
                signaturePara.Range.Text = "Методист\t\t\t\t\tЕ.П. Войтик";
                signaturePara.Range.Font.Size = 12;
                signaturePara.Range.Font.Bold = 0;
                signaturePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                signaturePara.Range.InsertParagraphAfter();

                object fileName = filePath;
                wordDoc.SaveAs2(ref fileName);
                wordDoc.Close();
                wordApp.Quit();

                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            }
            finally
            {
                if (wordDoc != null)
                {
                    try { wordDoc.Close(false); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc); }
                    catch { }
                }
                if (wordApp != null)
                {
                    try { wordApp.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp); }
                    catch { }
                }
            }
        }

        /// Копирование таблицы в буфер обмена в формате, подходящем для Word/PowerPoint
        private void CopyTableButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (currentRatingList == null || !currentRatingList.Any())
                {
                    CustomMessageBox.Show("Нет данных для копирования", "Внимание",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Warning);
                    return;
                }

                var clipboardText = new System.Text.StringBuilder();

                // Заголовки
                clipboardText.AppendLine("№\tФИО\tМероприятий\tПобед\tКурс\tГруппа");

                // Данные
                foreach (var item in currentRatingList)
                {
                    clipboardText.AppendLine($"{item.Position}\t{item.FullName}\t{item.EventCount}\t{item.WinsCount}\t{item.Course}\t{item.Group}");
                }

                // Копируем в буфер обмена
                Clipboard.SetText(clipboardText.ToString());

                CustomMessageBox.Show("Таблица скопирована в буфер обмена!\n",
                    "Копирование выполнено",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка копирования: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private async Task<List<MonthlyStats>> LoadAllMonthsDataAsync()
        {
            try
            {
                var currentDate = DateTime.Now;
                var monthsData = new List<MonthlyStats>();

                // Берем данные за последние 24 месяца (2 года) или все доступные
                for (int i = 23; i >= 0; i--)
                {
                    var monthDate = currentDate.AddMonths(-i);
                    var firstDayOfMonth = new DateTime(monthDate.Year, monthDate.Month, 1);
                    var lastDayOfMonth = firstDayOfMonth.AddMonths(1).AddDays(-1);

                    var count = await db.Events
                        .Where(o => o.event_date >= firstDayOfMonth && o.event_date <= lastDayOfMonth)
                        .CountAsync();

                    // Детальная статистика по мероприятиям за месяц
                    var eventsList = await db.Events
                 .Where(o => o.event_date >= firstDayOfMonth && o.event_date <= lastDayOfMonth)
                 .Select(o => new EventInfo  // Используем EventInfo вместо анонимного типа
                 {
                     event_name = o.event_name,
                     event_level = o.event_level,
                     event_date = o.event_date
                 })
                 .ToListAsync();

                    monthsData.Add(new MonthlyStats
                    {
                        Year = monthDate.Year,
                        MonthNumber = monthDate.Month,
                        MonthName = monthDate.ToString("MMMM", System.Globalization.CultureInfo.GetCultureInfo("ru-RU")),
                        MonthNameShort = monthDate.ToString("MMM", System.Globalization.CultureInfo.GetCultureInfo("ru-RU")).ToUpper(),
                        EventCount = count,
                        EventsList = eventsList
                    });
                }

                // Фильтруем только месяцы с событиями
                return monthsData.Where(m => m.EventCount > 0 || monthsData.IndexOf(m) >= monthsData.Count - 12).ToList();
            }
            catch (Exception ex)
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    CustomMessageBox.Show("Ошибка загрузки данных для экспорта: " + ex.Message, "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                });
                return new List<MonthlyStats>();
            }
        }

        private async void ExportEventsTableToWord()
        {
            try
            {
                SaveFileDialog dialog = new SaveFileDialog
                {
                    Filter = "Word документы (*.docx)|*.docx",
                    FileName = "Отчет_Мероприятия_по_месяцам_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".docx",
                    DefaultExt = ".docx"
                };

                if (dialog.ShowDialog() == true)
                {
                    await ExportEventsDataToWord(dialog.FileName);
                    CustomMessageBox.Show("Отчет по мероприятиям успешно экспортирован в Word!", "Успех",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show("Ошибка экспорта: " + ex.Message, "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private async Task ExportEventsDataToWord(string filePath)
        {
            Word.Application wordApp = null;
            Word.Document wordDoc = null;

            try
            {
                var allMonthsData = await LoadAllMonthsDataAsync();

                wordApp = new Word.Application { Visible = false };
                wordDoc = wordApp.Documents.Add();

                // Настройка страницы
                wordDoc.PageSetup.LeftMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.RightMargin = wordApp.CentimetersToPoints(2.5f);
                wordDoc.PageSetup.TopMargin = wordApp.CentimetersToPoints(2f);
                wordDoc.PageSetup.BottomMargin = wordApp.CentimetersToPoints(2f);
                wordDoc.PageSetup.Orientation = Word.WdOrientation.wdOrientLandscape;

                // Заголовок
                Word.Paragraph titlePara = wordDoc.Paragraphs.Add();
                titlePara.Range.Text = "Частное учреждение образования";
                titlePara.Range.Font.Size = 14;
                titlePara.Range.Font.Bold = 0;
                titlePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara.Range.InsertParagraphAfter();

                Word.Paragraph titlePara2 = wordDoc.Paragraphs.Add();
                titlePara2.Range.Text = "«Колледж бизнеса и права»";
                titlePara2.Range.Font.Size = 14;
                titlePara2.Range.Font.Bold = 0;
                titlePara2.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                titlePara2.Range.InsertParagraphAfter();

                wordDoc.Paragraphs.Add().Range.InsertParagraphAfter();

                // Название отчета
                Word.Paragraph reportTitle = wordDoc.Paragraphs.Add();
                reportTitle.Range.Text = "Отчет по количеству мероприятий";
                reportTitle.Range.Font.Size = 14;
                reportTitle.Range.Font.Bold = 1;
                reportTitle.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                reportTitle.Range.InsertParagraphAfter();

                Word.Paragraph subtitle = wordDoc.Paragraphs.Add();
                subtitle.Range.Text = "(помесячная детализация)";
                subtitle.Range.Font.Size = 12;
                reportTitle.Range.Font.Bold = 1;
                subtitle.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                subtitle.Range.InsertParagraphAfter();

                Word.Paragraph datePara = wordDoc.Paragraphs.Add();
                datePara.Range.Text = DateTime.Now.ToString("dd.MM.yyyy HH:mm");
                datePara.Range.Font.Size = 14;
                datePara.Range.Font.Bold = 0;
                datePara.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                datePara.Range.InsertParagraphAfter();

                var totalEvents = allMonthsData.Sum(m => m.EventCount);
                var monthsWithEvents = allMonthsData.Count(m => m.EventCount > 0);
                var avgPerMonth = monthsWithEvents > 0 ? (double)totalEvents / monthsWithEvents : 0;

                Word.Paragraph statsTitle = wordDoc.Paragraphs.Add();
                statsTitle.Range.Text = "Общая статистика:";
                statsTitle.Range.Font.Size = 14;
                statsTitle.Range.Font.Bold = 0;
                statsTitle.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                statsTitle.Range.InsertParagraphAfter();

                Word.Paragraph statsPara = wordDoc.Paragraphs.Add();
                statsPara.Range.Text = $"• Всего мероприятий за весь период: {totalEvents}\n" +
                                       $"• Количество месяцев с мероприятиями: {monthsWithEvents}\n" +
                                       $"• Среднее количество мероприятий в месяц: {avgPerMonth:F1}\n" +
                                       $"• Период: {allMonthsData.FirstOrDefault()?.MonthName} {allMonthsData.FirstOrDefault()?.Year} - {allMonthsData.LastOrDefault()?.MonthName} {allMonthsData.LastOrDefault()?.Year}";
                statsPara.Range.Font.Size = 12;
                statsPara.Range.InsertParagraphAfter();
                statsPara.Range.InsertParagraphAfter();

                Word.Paragraph tableTitle = wordDoc.Paragraphs.Add();
                tableTitle.Range.Text = "Сводная таблица по месяцам:";
                tableTitle.Range.Font.Size = 14;
                tableTitle.Range.Font.Bold = 1;
                tableTitle.Range.InsertParagraphAfter();
                tableTitle.Range.InsertParagraphAfter();

                Word.Table summaryTable = wordDoc.Tables.Add(
                    wordDoc.Range(wordDoc.Paragraphs.Last.Range.Start, wordDoc.Paragraphs.Last.Range.Start),
                    allMonthsData.Count + 1, 4);

                summaryTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                summaryTable.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                summaryTable.Range.Font.Size = 11;

                string[] summaryHeaders = { "№", "Месяц/Год", "Кол-во мероприятий", "% от общего" };
                for (int i = 0; i < summaryHeaders.Length; i++)
                {
                    var cell = summaryTable.Cell(1, i + 1);
                    cell.Range.Text = summaryHeaders[i];
                    cell.Range.Font.Bold = 1;
                    cell.Range.Font.Size = 12;
                    cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    cell.Shading.BackgroundPatternColor = Word.WdColor.wdColorGray15;
                }

                int rowIndex = 2;
                foreach (var month in allMonthsData)
                {
                    double percentage = totalEvents > 0 ? (double)month.EventCount / totalEvents * 100 : 0;

                    summaryTable.Cell(rowIndex, 1).Range.Text = (rowIndex - 1).ToString();
                    summaryTable.Cell(rowIndex, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    summaryTable.Cell(rowIndex, 2).Range.Text = $"{month.MonthName} {month.Year}";
                    summaryTable.Cell(rowIndex, 2).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    summaryTable.Cell(rowIndex, 3).Range.Text = month.EventCount.ToString();
                    summaryTable.Cell(rowIndex, 3).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    if (month.EventCount > 0)
                        summaryTable.Cell(rowIndex, 3).Range.Font.Bold = 1;

                    summaryTable.Cell(rowIndex, 4).Range.Text = percentage.ToString("F1") + "%";
                    summaryTable.Cell(rowIndex, 4).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    rowIndex++;
                }

                summaryTable.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);

                Word.Paragraph signature = wordDoc.Paragraphs.Add();
                signature.Range.Text = "\nМетодист __________________ Е.П. Войтик";
                signature.Range.Font.Size = 14;
                signature.Range.Font.Bold = 0;
                signature.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;

                object fileName = filePath;
                wordDoc.SaveAs2(ref fileName);
                wordDoc.Close();
                wordApp.Quit();
            }
            finally
            {
                if (wordDoc != null)
                {
                    try { wordDoc.Close(false); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc); }
                    catch { }
                }
                if (wordApp != null)
                {
                    try { wordApp.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp); }
                    catch { }
                }
            }
        }

        private void ExportEventsTableButton_Click(object sender, RoutedEventArgs e)
        {
            ExportEventsTableToWord();
        }

        /// Экранирование HTML символов
        private string EscapeHtml(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("&", "&amp;")
                       .Replace("<", "&lt;")
                       .Replace(">", "&gt;")
                       .Replace("\"", "&quot;")
                       .Replace("'", "&#39;");
        }

        private class MonthlyStats
        {
            public int Year { get; set; }
            public int MonthNumber { get; set; }
            public string MonthName { get; set; }
            public string MonthNameShort { get; set; }
            public int EventCount { get; set; }
            public List<EventInfo> EventsList { get; set; }
        }

        private class EventInfo
        {
            public string event_name { get; set; }
            public string event_level { get; set; }
            public DateTime event_date { get; set; }
        }

        private class MonthData
        {
            public string MonthName { get; set; }
            public int MonthNumber { get; set; }
            public int Year { get; set; }
            public int EventCount { get; set; }
        }

        private class RatingItem
        {
            public int Position { get; set; }
            public string FullName { get; set; }
            public int EventCount { get; set; }
            public int WinsCount { get; set; }
            public int Course { get; set; }
            public string Group { get; set; }
        }

        private class SpecializationStat
        {
            public string Specialization { get; set; }
            public int StudentCount { get; set; }
            public int EventCount { get; set; }
            public Brush Color { get; set; }
        }

        private class GroupStat
        {
            public string GroupName { get; set; }
            public int StudentCount { get; set; }
        }
    }
}