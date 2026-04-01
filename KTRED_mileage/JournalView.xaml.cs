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
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace KTRED_mileage
{
    /// <summary>
    /// Interaction logic for JournalView.xaml
    /// </summary>
    public partial class JournalView : UserControl
    {
        public JournalViewModel ViewModel { get; }

        public JournalView()
        {
            InitializeComponent();

            ViewModel = new JournalViewModel();
            DataContext = ViewModel;
            ViewModel.HistoryTasks.CollectionChanged += (_, __) =>
            {
                UpdateHistoryVisibility();
            };

            ViewModel.LoadTodayTasks();
        }
        private void AddTaskButton_Click(object sender, System.Windows.RoutedEventArgs e)
        {
            ViewModel.AddTask();
        }

        private void SaveTaskButton_Click(object sender, RoutedEventArgs e)
        {
            ViewModel.SaveTodayTasks();
            MessageBox.Show(
                "Зміни в журналі збережені.",
                "Журнал",
                MessageBoxButton.OK,
                MessageBoxImage.Information
            );

        }
        private void ShowHistoryButton_Click(object sender, RoutedEventArgs e)
        {
            if (!HistoryDatePicker.SelectedDate.HasValue)
            {
                MessageBox.Show(
                    "Оберіть дату для перегляду журналу.",
                    "Журнал",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
                return;
            }

            ViewModel.LoadHistoryTasks(HistoryDatePicker.SelectedDate.Value);
        }


        private void DeleteTaskButton_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as Button)?.DataContext is JournalTask task)
            {
                var result = MessageBox.Show(
                    "Видалити цю задачу?",
                    "Підтвердження",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Warning
                );

                if (result == MessageBoxResult.Yes)
                {
                    ViewModel.DeleteTask(task);
                }
            }
        }
        private void UpdateHistoryVisibility()
        {
            if (ViewModel.HistoryTasks.Count == 0)
            {
                EmptyHistoryText.Visibility = Visibility.Visible;
                HistoryItems.Visibility = Visibility.Collapsed;
            }
            else
            {
                EmptyHistoryText.Visibility = Visibility.Collapsed;
                HistoryItems.Visibility = Visibility.Visible;
            }
        }
        private void ReloadTasksButton_Click(object sender, RoutedEventArgs e)
        {
            ViewModel.LoadTodayTasks();
        }

    }
}
