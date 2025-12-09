using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Data;
using System.Windows.Media;

namespace KTRED_mileage
{
    public class MileageToBackgroundConverter : IValueConverter
    {
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is double mileage)
            {
                if (mileage >= 22000)
                    return new SolidColorBrush(Colors.GreenYellow);
                if (mileage >= 19000)
                    return new SolidColorBrush(Colors.LightGreen);
                if (mileage >= 18000)
                    return new SolidColorBrush(Colors.Yellow);
                if (mileage >= 16000)
                    return new SolidColorBrush(Colors.Orange);


                return new SolidColorBrush(Colors.LightGreen);
            }
            return Brushes.Transparent;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}
