using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Data.Entity.Core.Objects;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace GenioStudentsApp
{
    public partial class StudentInfoWindow : Window
    {
        private int studentId;
        private GenioStudentsApp.Student studentData;
        private string currentPhotoPath = null;
        private string newPhotoPath = null;
        private bool hasChanges = false;
        private bool isDeleting = false; // Флаг для отслеживания операции удаления
        private Dictionary<int, string> groupsDict = new Dictionary<int, string>();
        private List<Specialization> specializations = new List<Specialization>();

        public StudentInfoWindow(int studentId)
        {
            InitializeComponent();
            this.studentId = studentId;
            Loaded += StudentInfoWindow_Loaded;
            ThemeManager.Instance.ThemeChanged += OnThemeChanged;
        }

        private void OnThemeChanged(object sender, bool isDarkTheme)
        {
            Dispatcher.Invoke(() =>
            {
                var brush = Application.Current.Resources["WindowBackground"] as Brush;
                if (brush != null) Background = brush;
            });
        }

        private void StudentInfoWindow_Loaded(object sender, RoutedEventArgs e)
        {
            LoadGroupsAndSpecializations();
            LoadStudentData();
            LoadStudentPhoto();
        }
        private void LoadGroupsAndSpecializations()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var groups = context.usp_Groups_GetAll(false).ToList();
                    groupsDict = groups.ToDictionary(g => g.group_id, g => g.group_name);

                    var specs = context.usp_Specializations_GetAll().ToList();
                    specializations = specs.Select(s => new Specialization
                    {
                        specialization_id = s.specialization_id,
                        spec_name = s.spec_name
                    }).ToList();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки справочников: {ex.Message}");
            }
        }
        private void LoadStudentData()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var result = context.usp_Students_GetByIdWithDetails(studentId).FirstOrDefault();

                    if (result == null)
                    {
                        CustomMessageBox.Show("Студент не найден", "Ошибка",
                            CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                        Close();
                        return;
                    }

                    studentData = new GenioStudentsApp.Student
                    {
                        student_id = result.student_id,
                        last_name = result.last_name,
                        first_name = result.first_name,
                        middle_name = result.middle_name,
                        birth_date = result.birth_date,
                        phone = result.phone,
                        home_phone = result.home_phone,
                        admission_date = result.admission_date,
                        graduation_date = result.graduation_date,
                        course_number = result.course_number,
                        group_id = result.group_id
                    };

                    TitleTextBlock.Text = $"{studentData.last_name} {studentData.first_name} {studentData.middle_name}";

                    string groupName = groupsDict.ContainsKey(studentData.group_id) ? groupsDict[studentData.group_id] : "Не указана";
                    string specName = GetSpecializationName(studentData.group_id);

                    var labels = new[]
                    {
                        "Дата рождения:", "Курс:", "Группа:", "Специальность:",
                        "Дата поступления:", "Дата окончания:", "Телефон:", "Домашний телефон:"
                    };

                    var values = new[]
                    {
                        studentData.birth_date.ToString("dd.MM.yyyy"),
                        studentData.course_number.ToString(),
                        groupName,
                        specName,
                        studentData.admission_date.ToString("dd.MM.yyyy"),
                        studentData.graduation_date?.ToString("dd.MM.yyyy") ?? "Не указано",
                        studentData.phone ?? "Не указано",
                        studentData.home_phone ?? "Не указано"
                    };

                    InfoGrid.Children.Clear();

                    for (int i = 0; i < labels.Length; i++)
                    {
                        var label = new TextBlock
                        {
                            Text = labels[i],
                            FontSize = 12,
                            FontWeight = FontWeights.SemiBold,
                            Foreground = (SolidColorBrush)Application.Current.Resources["LightTextColor"],
                            VerticalAlignment = VerticalAlignment.Center,
                            Margin = new Thickness(0, 0, 15, 4)
                        };
                        Grid.SetRow(label, i);
                        Grid.SetColumn(label, 0);
                        InfoGrid.Children.Add(label);

                        var value = new TextBlock
                        {
                            Text = values[i],
                            FontSize = 12,
                            Foreground = (SolidColorBrush)Application.Current.Resources["LightTextColor"],
                            Opacity = 0.8,
                            VerticalAlignment = VerticalAlignment.Center,
                            Margin = new Thickness(0, 0, 0, 4),
                            TextWrapping = TextWrapping.Wrap
                        };
                        Grid.SetRow(value, i);
                        Grid.SetColumn(value, 1);
                        InfoGrid.Children.Add(value);
                    }
                }
            }
            catch (Exception ex)
            {
                CustomMessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка",
                    CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
            }
        }

        private string GetSpecializationName(int groupId)
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var group = context.usp_Groups_GetById(groupId).FirstOrDefault();
                    if (group != null)
                    {
                        int? specId = group.specialization_id;
                        if (specId.HasValue)
                        {
                            var spec = specializations.FirstOrDefault(s => s.specialization_id == specId.Value);
                            return spec?.spec_name ?? "Не указана";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка получения специальности: {ex.Message}");
            }
            return "Не указана";
        }

        private void LoadStudentPhoto()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var honorRecords = context.usp_HonorBoard_GetAll().ToList();

                    var studentPhoto = honorRecords
                        .Where(h => GetStudentIdFromRecord(h) == studentId)
                        .Select(h => GetPhotoPathFromRecord(h))
                        .FirstOrDefault(p => !string.IsNullOrEmpty(p) && File.Exists(p));

                    if (!string.IsNullOrEmpty(studentPhoto) && File.Exists(studentPhoto))
                    {
                        currentPhotoPath = studentPhoto;
                        newPhotoPath = studentPhoto;
                    }
                    else
                    {
                        string photosFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StudentPhotos");
                        if (Directory.Exists(photosFolder))
                        {
                            var existingPhoto = Directory.GetFiles(photosFolder, $"{studentId}_*").FirstOrDefault();
                            if (!string.IsNullOrEmpty(existingPhoto) && File.Exists(existingPhoto))
                            {
                                currentPhotoPath = existingPhoto;
                                newPhotoPath = existingPhoto;
                            }
                        }
                    }
                }

                UpdatePhotoDisplay();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки фото: {ex.Message}");
                currentPhotoPath = null;
                newPhotoPath = null;
                UpdatePhotoDisplay();
            }
        }

        private void UpdatePhotoDisplay()
        {
            string displayPath = !string.IsNullOrEmpty(newPhotoPath) && File.Exists(newPhotoPath) ? newPhotoPath : currentPhotoPath;

            if (!string.IsNullOrEmpty(displayPath) && File.Exists(displayPath))
            {
                StudentPhotoImage.Source = LoadImageFromPath(displayPath);
                DeletePhotoButton.Visibility = Visibility.Visible;
                AddPhotoButton.ToolTip = "Изменить фото";
            }
            else
            {
                StudentPhotoImage.Source = LoadPlaceholderImage();
                DeletePhotoButton.Visibility = Visibility.Collapsed;
                AddPhotoButton.ToolTip = "Добавить фото";
            }
        }

        private BitmapImage LoadImageFromPath(string imagePath)
        {
            try
            {
                if (string.IsNullOrEmpty(imagePath))
                    return LoadPlaceholderImage();

                if (File.Exists(imagePath))
                    return LoadBitmapImage(imagePath);

                string fileName = Path.GetFileName(imagePath);
                if (!string.IsNullOrEmpty(fileName))
                {
                    string photosPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StudentPhotos", fileName);
                    if (File.Exists(photosPath))
                        return LoadBitmapImage(photosPath);
                }

                string relativePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, imagePath);
                if (File.Exists(relativePath))
                    return LoadBitmapImage(relativePath);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки изображения: {ex.Message}");
            }
            return LoadPlaceholderImage();
        }

        private BitmapImage LoadBitmapImage(string filePath)
        {
            try
            {
                var bitmap = new BitmapImage();
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.UriSource = new Uri(filePath, UriKind.Absolute);
                bitmap.EndInit();
                bitmap.Freeze();
                return bitmap;
            }
            catch
            {
                return null;
            }
        }

        private BitmapImage LoadPlaceholderImage()
        {
            try
            {
                string imagesFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images");
                string placeholderPath = Path.Combine(imagesFolder, "placeholder.jpg");

                if (File.Exists(placeholderPath))
                {
                    return LoadBitmapImage(placeholderPath);
                }

                string[] possiblePaths = new[]
                {
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "placeholder.png"),
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "placeholder.jpg"),
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "placeholder.png"),
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "placeholder.jpg"),
                    "pack://application:,,,/Images/placeholder.jpg",
                    "pack://application:,,,/Images/placeholder.png"
                };

                foreach (var path in possiblePaths)
                {
                    try
                    {
                        if (path.StartsWith("pack://"))
                        {
                            var bitmap = new BitmapImage(new Uri(path, UriKind.RelativeOrAbsolute));
                            bitmap.Freeze();
                            return bitmap;
                        }
                        else if (File.Exists(path))
                        {
                            return LoadBitmapImage(path);
                        }
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки placeholder: {ex.Message}");
            }

            var emptyBitmap = new BitmapImage();
            emptyBitmap.Freeze();
            return emptyBitmap;
        }

        private void AddPhotoButton_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog
            {
                Title = "Выберите фото студента",
                Filter = "Изображения (*.jpg;*.jpeg;*.png;*.bmp;*.gif)|*.jpg;*.jpeg;*.png;*.bmp;*.gif|Все файлы (*.*)|*.*",
                FilterIndex = 1
            };

            if (openFileDialog.ShowDialog() == true)
            {
                string targetDirectory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StudentPhotos");
                if (!Directory.Exists(targetDirectory))
                {
                    Directory.CreateDirectory(targetDirectory);
                }

                string fileName = $"{studentId}_{DateTime.Now.Ticks}{Path.GetExtension(openFileDialog.FileName)}";
                string targetPath = Path.Combine(targetDirectory, fileName);

                try
                {
                    File.Copy(openFileDialog.FileName, targetPath, true);
                    newPhotoPath = targetPath;
                    hasChanges = true;
                    isDeleting = false;
                    UpdatePhotoDisplay();
                    CloseButton.Content = "Сохранить и закрыть";
                    CloseButton.Background = (SolidColorBrush)Application.Current.Resources["AccentColor"];
                }
                catch (Exception ex)
                {
                    CustomMessageBox.Show($"Ошибка копирования файла: {ex.Message}", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void DeletePhotoButton_Click(object sender, RoutedEventArgs e)
        {
            var result = CustomMessageBox.Show("Удалить фото студента?", "Подтверждение",
                CustomMessageBoxButton.YesNo, CustomMessageBoxIcon.Question);

            if (result == CustomMessageBoxResult.Yes)
            {
                try
                {
                    if (!string.IsNullOrEmpty(newPhotoPath) && File.Exists(newPhotoPath) && newPhotoPath != currentPhotoPath)
                    {
                        try { File.Delete(newPhotoPath); } catch { }
                    }

                    newPhotoPath = null;
                    hasChanges = true;
                    isDeleting = true;
                    UpdatePhotoDisplay();

                    // Сразу сохраняем изменения и закрываем окно
                    SaveChangesToDatabase();

                    CustomMessageBox.Show("Фото удалено", "Успех",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);

                    Close();
                }
                catch (Exception ex)
                {
                    CustomMessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                }
            }
        }

        private void SaveChangesToDatabase()
        {
            try
            {
                using (var context = new GenioStudentsEntities())
                {
                    var honorRecords = context.usp_HonorBoard_GetAll().ToList();
                    var studentHonors = honorRecords.Where(h => GetStudentIdFromRecord(h) == studentId).ToList();

                    string finalPhotoPath = null;

                    if (!string.IsNullOrEmpty(newPhotoPath) && File.Exists(newPhotoPath))
                    {
                        finalPhotoPath = newPhotoPath;

                        if (!string.IsNullOrEmpty(currentPhotoPath) &&
                            File.Exists(currentPhotoPath) &&
                            currentPhotoPath != newPhotoPath)
                        {
                            try { File.Delete(currentPhotoPath); } catch { }
                        }
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(currentPhotoPath) && File.Exists(currentPhotoPath))
                        {
                            try { File.Delete(currentPhotoPath); } catch { }
                        }
                    }

                    if (studentHonors.Any())
                    {
                        foreach (var honor in studentHonors)
                        {
                            int honorId = GetHonorIdFromRecord(honor);
                            if (honorId > 0)
                            {
                                context.usp_HonorBoard_UpdatePhoto(honorId, finalPhotoPath);
                            }
                        }
                    }
                    else if (!string.IsNullOrEmpty(finalPhotoPath))
                    {
                        ObjectParameter honorIdParam = new ObjectParameter("honor_id", typeof(int));
                        context.usp_HonorBoard_Insert(studentId, DateTime.Now, finalPhotoPath, honorIdParam);
                    }

                    currentPhotoPath = finalPhotoPath;
                    newPhotoPath = finalPhotoPath;
                    hasChanges = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка сохранения фото: {ex.Message}");
                throw;
            }
        }

        private int GetStudentIdFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("student_id");
                if (property != null)
                    return (int)property.GetValue(record);
            }
            catch { }
            return 0;
        }

        private string GetPhotoPathFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("photo_path");
                if (property != null)
                    return property.GetValue(record) as string;
            }
            catch { }
            return null;
        }

        private int GetHonorIdFromRecord(dynamic record)
        {
            try
            {
                var property = record.GetType().GetProperty("honor_id");
                if (property != null)
                    return (int)property.GetValue(record);
            }
            catch { }
            return 0;
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            if (hasChanges && !isDeleting)
            {
                try
                {
                    SaveChangesToDatabase();
                    CustomMessageBox.Show("Фото успешно сохранено", "Успех",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    CustomMessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка",
                        CustomMessageBoxButton.OK, CustomMessageBoxIcon.Error);
                    return;
                }
            }
            Close();
        }
    }
}