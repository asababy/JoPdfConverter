using System;
using System.Globalization;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Core;
using ExcelToPdfConverter.Models.Core;

namespace ExcelToPdfConverter.Helpers
{
    /// <summary>
    /// 进度转换器 - 用于计算进度条宽度
    /// </summary>
    public class ProgressConverter : IMultiValueConverter
    {
        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture)
        {
            if (values.Length < 3)
                return 0;

            if (values[0] is double value && values[1] is double maximum && values[2] is double width)
            {
                if (maximum <= 0)
                    return 0;

                double percentage = value / maximum;
                return percentage * width;
            }

            return 0;
        }

        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    /// <summary>
    /// 状态到颜色转换器
    /// </summary>
    public class StatusToColorConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is ConversionStatus status)
            {
                return status switch
                {
                    ConversionStatus.Pending => new SolidColorBrush(Color.FromRgb(158, 158, 158)),
                    ConversionStatus.Processing => new SolidColorBrush(Color.FromRgb(54, 153, 255)),
                    ConversionStatus.Completed => new SolidColorBrush(Color.FromRgb(0, 200, 83)),
                    ConversionStatus.Failed => new SolidColorBrush(Color.FromRgb(241, 65, 108)),
                    ConversionStatus.Skipped => new SolidColorBrush(Color.FromRgb(255, 165, 0)),
                    _ => new SolidColorBrush(Color.FromRgb(158, 158, 158))
                };
            }
            return new SolidColorBrush(Color.FromRgb(158, 158, 158));
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    /// <summary>
    /// 页面模式到页面大小启用状态转换器
    /// </summary>
    public class PageModeToPageSizeEnabledConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            // 检查是否为PdfPageMode枚举或字符串
            if (value is PdfPageMode pageMode)
            {
                // 只有在Fixed模式下才启用页面大小选择
                bool isEnabled = pageMode == PdfPageMode.Fixed;
                
                // 处理不同的转换参数
                if (parameter?.ToString() == "InvertVisibility")
                {
                    return isEnabled ? Visibility.Collapsed : Visibility.Visible;
                }
                else if (parameter?.ToString() == "DisabledForeground")
                {
                    return isEnabled ? "#7E8299" : "#B5B5C3";
                }
                else if (targetType == typeof(Visibility))
                {
                    // 当目标类型是Visibility时，返回可见性状态
                    return isEnabled ? Visibility.Visible : Visibility.Collapsed;
                }
                
                return isEnabled;
            }
            else if (value is string pageModeString)
            {
                // 兼容字符串绑定
                bool isEnabled = pageModeString == "Fixed";
                
                if (parameter?.ToString() == "InvertVisibility")
                {
                    return isEnabled ? Visibility.Collapsed : Visibility.Visible;
                }
                else if (parameter?.ToString() == "DisabledForeground")
                {
                    return isEnabled ? "#7E8299" : "#B5B5C3";
                }
                else if (targetType == typeof(Visibility))
                {
                    // 当目标类型是Visibility时，返回可见性状态
                    return isEnabled ? Visibility.Visible : Visibility.Collapsed;
                }
                
                return isEnabled;
            }
            return false;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}