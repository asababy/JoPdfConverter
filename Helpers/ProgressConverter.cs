using System;
using System.Globalization;
using System.Windows.Data;

namespace ExcelToPdfConverter.Helpers
{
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
}