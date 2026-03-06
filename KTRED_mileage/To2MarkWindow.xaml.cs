using Microsoft.EntityFrameworkCore;
using MongoDB.Driver;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace KTRED_mileage
{
    /// <summary>
    /// Interaction logic for To2MarkWindow.xaml
    /// </summary>
    public partial class To2MarkWindow : Window
    {
        public DateTime SelectedTo2Date { get; private set; }
        public double AfterTo2Mileage { get; private set; }
        public To2MarkWindow()
        {
            InitializeComponent();
        }

        private void CheckTo2CancelButton_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private async void CheckTo2SaveButton_Click(object sender, RoutedEventArgs e)
        {
            if (To2DatePicker.SelectedDate == null)
                return;

            if (!double.TryParse(AfterTo2MileageTextbox.Text, out double mileage))
                return;

            SelectedTo2Date = To2DatePicker.SelectedDate.Value.ToLocalTime();
            AfterTo2Mileage = mileage;

            DialogResult = true;
            Close();
        }
    }
}
