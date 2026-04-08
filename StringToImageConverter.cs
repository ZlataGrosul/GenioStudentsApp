using System;
using System.Globalization;
using System.IO;
using System.Windows.Data;
using System.Windows.Media.Imaging;

namespace GenioStudentsApp.Converters
{
    public class StringToImageConverter : IValueConverter
    {
        private static BitmapImage _placeholderImage = null;

        private static BitmapImage PlaceholderImage
        {
            get
            {
                if (_placeholderImage == null)
                {
                    try
                    {
                        // Прямой путь к папке Images
                        string imagesFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images");
                        string placeholderPath = Path.Combine(imagesFolder, "placeholder.jpg");

                        if (File.Exists(placeholderPath))
                        {
                            var bitmap = new BitmapImage();
                            bitmap.BeginInit();
                            bitmap.CacheOption = BitmapCacheOption.OnLoad;
                            bitmap.UriSource = new Uri(placeholderPath, UriKind.Absolute);
                            bitmap.EndInit();
                            bitmap.Freeze();
                            _placeholderImage = bitmap;
                        }
                        else
                        {
                            // Пробуем pack URI
                            var uri = new Uri("pack://application:,,,/Images/placeholder.jpg", UriKind.RelativeOrAbsolute);
                            var bitmap = new BitmapImage();
                            bitmap.BeginInit();
                            bitmap.CacheOption = BitmapCacheOption.OnLoad;
                            bitmap.UriSource = uri;
                            bitmap.EndInit();
                            bitmap.Freeze();
                            _placeholderImage = bitmap;
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"Ошибка загрузки placeholder: {ex.Message}");
                        _placeholderImage = new BitmapImage();
                        _placeholderImage.Freeze();
                    }
                }
                return _placeholderImage;
            }
        }

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            string path = value as string;

            if (string.IsNullOrEmpty(path))
                return PlaceholderImage;

            try
            {
                string absolutePath = path;

                if (!Path.IsPathRooted(path) && !path.StartsWith("pack://"))
                {
                    absolutePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, path);
                }

                if (File.Exists(absolutePath))
                {
                    return LoadBitmapImage(absolutePath);
                }

                string fileName = Path.GetFileName(path);
                if (!string.IsNullOrEmpty(fileName))
                {
                    string photosPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StudentPhotos", fileName);
                    if (File.Exists(photosPath))
                    {
                        return LoadBitmapImage(photosPath);
                    }
                }

                string debugPhotosPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StudentPhotos", Path.GetFileName(path));
                if (File.Exists(debugPhotosPath))
                {
                    return LoadBitmapImage(debugPhotosPath);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки изображения: {ex.Message}");
            }

            return PlaceholderImage;
        }

        private BitmapImage LoadBitmapImage(string filePath)
        {
            try
            {
                if (File.Exists(filePath))
                {
                    var bitmap = new BitmapImage();
                    bitmap.BeginInit();
                    bitmap.CacheOption = BitmapCacheOption.OnLoad;
                    bitmap.UriSource = new Uri(filePath, UriKind.Absolute);
                    bitmap.EndInit();
                    bitmap.Freeze();
                    return bitmap;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Ошибка загрузки {filePath}: {ex.Message}");
            }
            return PlaceholderImage;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}