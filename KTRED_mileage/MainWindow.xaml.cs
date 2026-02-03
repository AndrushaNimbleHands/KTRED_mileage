using ClosedXML.Excel;
using DocumentFormat.OpenXml.Office2010.Excel;
using KTRED_mileage;
using Microsoft.EntityFrameworkCore;
using Microsoft.Win32;
using MongoDB.Bson;
using MongoDB.Driver;
using MongoDB.Driver.Core.Configuration;
using SharpCompress.Common;
using System.Collections.ObjectModel;
using System.IO;
using System.Reflection.Metadata;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using System.Xml.Linq;
using static KTRED_mileage.Utility;

namespace KTRED_mileage
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private ObservableCollection<Trolleybus> Trolleybuses { get; set; }
        private ObservableCollection<TrolleybusType> TrolleybusTypes { get; set; }
        private ObservableCollection<string> TrolleybusTypeNames { get; set; }
        private ObservableCollection<int> TrolleybusesTailNumbersList { get; set; }
        private ObservableCollection<TrolleybusData> TrolleybusCollection { get; set; }
        private MongoDbContext _dbContext = new MongoDbContext();
        private MainViewModel _viewModel;
        public string ExcelExportFileName = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Пробіги", $"Пробіги станом на 01.{DateTime.Now.AddMonths(0):MM}.{DateTime.Now.Year}.xlsx");
        public string ExcelExportAddingFileName = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Пробіги", "Пробіг загальний.xlsx");
        public string to2ExportFilePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Пробіги", "Розрахунок ТО-2.xlsx");
        public string to2ChooseFilePath = "";
        string type = "Богдан Т90110";

        public MainWindow()
        {
            InitializeComponent();
            _viewModel = new MainViewModel();
            DataContext = _viewModel;
            TrolleybusTypes = new ObservableCollection<TrolleybusType>();
            TrolleybusTypeNames = new ObservableCollection<string>();
            Trolleybuses = new ObservableCollection<Trolleybus>();
            TrolleybusCollection = new ObservableCollection<TrolleybusData>();
            TrolleybusTypes = _viewModel.TrolleybusTypes;
            TrolleybusTypeNames = _viewModel.TrolleybusTypeNames;
            Trolleybuses = _viewModel.Trolleybuses;
            TrolleybusCollection = _viewModel.TrolleybusCollection;
            int startYear = 2025;
            int currentYear = DateTime.Now.Year;
            for (int i = startYear; i <= currentYear; i++)
            {
                AddToFileYearComboBox.Items.Add(i.ToString());
                DisplayYearComboBox.Items.Add(i.ToString());
                AddYearMileageComboBox.Items.Add(i.ToString());
            }

            AddToFileMonthComboBox.SelectedIndex = DateTime.Now.Month - 1;
            AddToFileYearComboBox.SelectedItem = currentYear.ToString();
            DisplayMonthComboBox.SelectedIndex = DateTime.Now.Month - 1;
            DisplayYearComboBox.SelectedItem = currentYear.ToString();
            AddYearMileageComboBox.SelectedItem = currentYear.ToString();

        }

        private void NewTrolleybusInventoryNumberTextbox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            NewTrolleybusInventoryNumberTextbox.Foreground = new SolidColorBrush(Colors.Black);
        }
        private void NewTrolleybusTailNumberTextbox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            e.Handled = !Regex.IsMatch(e.Text, "^[0-9]+$");
            NewTrolleybusTailNumberTextbox.Foreground = new SolidColorBrush(Colors.Black);
        }
        private bool IsTailNumberUnique(string tailNumber)
        {
            if (!string.IsNullOrEmpty(tailNumber) && Trolleybuses.Any(tb => tb.tailNumber == Convert.ToInt32(tailNumber)))
            {
                MessageBox.Show(
                    "Такий бортовий номер вже присвоєно іншому тролейбусу!",
                    "Такий тролейбус вже існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
                return false;
            }
            return true;
        }
        private bool IsInventoryNumberUnique(string inventoryNumber)
        {
            if (!string.IsNullOrEmpty(inventoryNumber) && Trolleybuses.Any(tb => tb.inventoryNumber == inventoryNumber))
            {
                MessageBox.Show(
                   "Такий інвентарний номер вже присвоєно іншому тролейбусу!",
                   "Такий тролейбус вже існує!",
                   MessageBoxButton.OK,
                   MessageBoxImage.Warning
               );

                return false;
            }
            return true;
        }
        private bool IsAnyMileageFilled()
        {
            return !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerMonthTextbox.Text)
                || !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerTo2Textbox.Text)
                || !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerSr2Textbox.Text)
                || !string.IsNullOrWhiteSpace(NewTrolleybusMileageGeneralTextbox.Text)
                || NewTrolleybusLastTo2DatePicker.SelectedDate != null
                || NewTrolleybusLastSr2DatePicker.SelectedDate != null;
        }
        private bool IsAllMileageFilled()
        {
            return !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerMonthTextbox.Text)
                && !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerTo2Textbox.Text)
                && !string.IsNullOrWhiteSpace(NewTrolleybusMileagePerSr2Textbox.Text)
                && !string.IsNullOrWhiteSpace(NewTrolleybusMileageGeneralTextbox.Text)
                && NewTrolleybusLastTo2DatePicker.SelectedDate != null
                && NewTrolleybusLastSr2DatePicker.SelectedDate != null;
        }
        private void ClearAllFields()
        {
            NewTrolleybusTailNumberTextbox.Text = "";
            NewTrolleybusInventoryNumberTextbox.Text = "";
            NewTrolleybusStartDatePicker.SelectedDate = null;
            NewTrolleybusLastTo2DatePicker.SelectedDate = null;
            NewTrolleybusLastSr2DatePicker.SelectedDate = null;
            NewTrolleybusMileagePerMonthTextbox.Text = "";
            NewTrolleybusMileagePerTo2Textbox.Text = "";
            NewTrolleybusMileagePerSr2Textbox.Text = "";
            NewTrolleybusMileageGeneralTextbox.Text = "";
        }
        private async void NewTrolleybusAddButton_Click(object sender, RoutedEventArgs e)
        {
            string tailNumber = NewTrolleybusTailNumberTextbox.Text.Trim();
            string inventoryNumber = NewTrolleybusInventoryNumberTextbox.Text.Trim();

            if (NewTrolleybusTypeComboBox.SelectedValue != null)
                type = NewTrolleybusTypeComboBox.SelectedValue.ToString()!;

            bool baseFieldsInvalid =
                string.IsNullOrWhiteSpace(tailNumber)
                || string.IsNullOrWhiteSpace(inventoryNumber)
                || tailNumber.Length != 4
                || NewTrolleybusStartDatePicker.SelectedDate == null;

            bool anyMileageFilled = IsAnyMileageFilled();
            bool allMileageFilled = IsAllMileageFilled();
            if (baseFieldsInvalid || (anyMileageFilled && !allMileageFilled))
            {
                var result = MessageBox.Show(
                    "Ви заповнили не всі необхідні поля!\nПоля будуть очищені!",
                    "Некоректне заповнення",
                    MessageBoxButton.OKCancel,
                    MessageBoxImage.Warning);

                if (result == MessageBoxResult.OK)
                    ClearAllFields();

                return;
            }
            if (!IsTailNumberUnique(tailNumber))
            {
                NewTrolleybusTailNumberTextbox.Foreground = new SolidColorBrush(Colors.Red);
                return;
            }

            if (!IsInventoryNumberUnique(inventoryNumber))
            {
                NewTrolleybusInventoryNumberTextbox.Foreground = new SolidColorBrush(Colors.Red);
                return;
            }

            try
            {
                Trolleybus trolleybus;

                if (allMileageFilled)
                {
                    trolleybus = new Trolleybus(
                        Convert.ToInt16(tailNumber),
                        inventoryNumber,
                        NewTrolleybusStartDatePicker.SelectedDate!.Value.ToLocalTime(),
                        Convert.ToDouble(NewTrolleybusMileagePerMonthTextbox.Text.Replace('.', ',')),
                        Convert.ToDouble(NewTrolleybusMileagePerTo2Textbox.Text.Replace('.', ',')),
                        Convert.ToDouble(NewTrolleybusMileagePerSr2Textbox.Text.Replace('.', ',')),
                        Convert.ToDouble(NewTrolleybusMileageGeneralTextbox.Text.Replace('.', ',')),
                        NewTrolleybusLastTo2DatePicker.SelectedDate!.Value.ToLocalTime(),
                        NewTrolleybusLastSr2DatePicker.SelectedDate!.Value.ToLocalTime(),
                        type);
                }
                else
                {
                    trolleybus = new Trolleybus(
                        Convert.ToInt16(tailNumber),
                        inventoryNumber,
                        NewTrolleybusStartDatePicker.SelectedDate!.Value,
                        type);
                }

                Trolleybuses.Add(trolleybus);
                await _dbContext.Trolleybuses.InsertOneAsync(trolleybus);

                if (DataContext is MainViewModel vm)
                    await vm.LoadTrolleybusesNumbersAsync();

                MessageBox.Show(
                    "Тролейбус успішно додано.",
                    "Успіх",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);

                ClearAllFields();
            }
            catch (FormatException)
            {
                MessageBox.Show(
                    "Пробіги повинні бути числовими значеннями.",
                    "Помилка формату",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }
        public Trolleybus FindTrolleybus(int tailNumber)
        {
            var trolleybus = Trolleybuses.First(tb => tb.tailNumber == tailNumber);
            return trolleybus;
        }
        private object TrolleybusInfoToContext()
        {
            object context = null;
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null  ?
                     FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                     FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                context = new
                {
                    TailNumber = trolleybus.tailNumber,
                    InventoryNumber = trolleybus.inventoryNumber,
                    Type = trolleybus.type,
                    StartDate = trolleybus.startDate.ToLocalTime().ToString("dd.MM.yyyy"),
                    NextMonthTo2 = trolleybus.nextMonthTo2 ? "Так" : "Ні",
                    InRepair = trolleybus.inRepair ? "Так" : "Ні",
                    MonthMileage = $"{trolleybus.monthMileage} км",
                    To2Mileage = $"{trolleybus.to2Mileage} км",
                    Sr2Mileage = $"{trolleybus.sr2Mileage} км",
                    GeneralMileage = $"{trolleybus.generalMileage} км",
                    LastEditDate = trolleybus.lastEditDate.ToLocalTime().ToString("dd.MM.yyyy HH:mm:ss"),
                    LastTo2Date = trolleybus.lastTo2Date.ToLocalTime().ToString("dd.MM.yyyy"),
                    LastSr2Date = trolleybus.lastSr2Date.ToLocalTime().ToString("dd.MM.yyyy")
                };

            }
            catch (InvalidOperationException)
            {
                MessageBox.Show(
                    "Тролейбуса з таким бортовим номером не існує.\n" +
                    "Введіть правильний бортовий номер або виберіть його зі списку.",
                    "Тролейбусу не існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
                return context;
            }
            catch (NullReferenceException)
            {
                MessageBox.Show(
                        "Введіть бортовий номер тролейбуса або виберіть його зі списку.",
                        "Бортовий номер не введено!",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning
                    );

                return context;
            }
            catch (FormatException)
            {
                MessageBox.Show(
                        "Введіть бортовий номер тролейбуса або виберіть його зі списку.",
                        "Бортовий номер не введено!",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning
                    );

                return context;
            }
            return context;
        }
        private void EditTrolleybusChooseTrolleybusOkButton_Click(object sender, RoutedEventArgs e)
        {
            var info = TrolleybusInfoToContext();
            if (info != null)
            {
                EditTrolleybusInfoPanel.DataContext = info;
                EditTrolleybusInfoPanel.Visibility = Visibility.Visible;

                EditTrolleybusAllowEditingButton.Visibility = Visibility.Visible;
                EditTrolleybusDeleteButton.Visibility = Visibility.Visible;
            }
            else
            {
                EditTrolleybusInfoPanel.Visibility = Visibility.Collapsed;
                EditTrolleybusAllowEditingButton.Visibility = Visibility.Collapsed;
                EditTrolleybusDeleteButton.Visibility = Visibility.Collapsed;
            }

        }
        private void EditTrolleybusAllowEditingButton_Click(object sender, RoutedEventArgs e)
        {
            EditingGrid.Visibility = Visibility.Visible;
        }
        private async void EditTrolleybusSaveButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null ?
                 FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                 FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                var id = trolleybus.id;

                if (!IsTailNumberUnique(EditTrolleybusTailNumberTextbox.Text.Trim()))
                {
                    EditTrolleybusTailNumberTextbox.Foreground = new SolidColorBrush(Colors.Red);
                    return;
                }
                if (!IsInventoryNumberUnique(EditTrolleybusInventoryNumberTextbox.Text.Trim()))
                {
                    EditTrolleybusInventoryNumberTextbox.Foreground = new SolidColorBrush(Colors.Red);
                    return;
                }

                if (!string.IsNullOrEmpty(EditTrolleybusTailNumberTextbox.Text.Trim()))
                {
                    trolleybus.tailNumber = Convert.ToInt32(EditTrolleybusTailNumberTextbox.Text.Trim());
                    EditTrolleybusTailNumberTextbox.Text = string.Empty;
                }
                if (!string.IsNullOrEmpty(EditTrolleybusInventoryNumberTextbox.Text.Trim()))
                {
                    trolleybus.inventoryNumber = EditTrolleybusInventoryNumberTextbox.Text.Trim();
                    EditTrolleybusInventoryNumberTextbox.Text = string.Empty;
                }

                if (!string.IsNullOrEmpty(EditTrolleybusMileagePerMonthTextbox.Text.Trim()))
                {
                    trolleybus.monthMileage = Convert.ToDouble(EditTrolleybusMileagePerMonthTextbox.Text.Trim().Replace('.', ','));
                    EditTrolleybusMileagePerMonthTextbox.Text = string.Empty;
                }
                if (!string.IsNullOrEmpty(EditTrolleybusMileagePerTo2Textbox.Text.Trim()))
                {
                    trolleybus.to2Mileage = Convert.ToDouble(EditTrolleybusMileagePerTo2Textbox.Text.Trim().Replace('.', ','));
                    EditTrolleybusMileagePerTo2Textbox.Text = string.Empty;
                }
                if (!string.IsNullOrEmpty(EditTrolleybusMileagePerSr2Textbox.Text.Trim()))
                {
                    trolleybus.sr2Mileage = Convert.ToDouble(EditTrolleybusMileagePerSr2Textbox.Text.Trim().Replace('.', ','));
                    EditTrolleybusMileagePerSr2Textbox.Text = string.Empty;
                }
                if (!string.IsNullOrEmpty(EditTrolleybusMileageGeneralTextbox.Text.Trim()))
                {
                    trolleybus.generalMileage = Convert.ToDouble(EditTrolleybusMileageGeneralTextbox.Text.Trim().Replace('.', ','));
                    EditTrolleybusMileageGeneralTextbox.Text = string.Empty;
                }
                if (EditTrolleybusStartDatePicker.SelectedDate != null)
                {
                    trolleybus.startDate = EditTrolleybusStartDatePicker.SelectedDate.Value.ToLocalTime();
                    EditTrolleybusStartDatePicker.SelectedDate = null;
                }
                if (EditTrolleybusLastTo2DatePicker.SelectedDate != null)
                {
                    trolleybus.lastTo2Date = EditTrolleybusLastTo2DatePicker.SelectedDate.Value.ToLocalTime();
                    EditTrolleybusLastTo2DatePicker.SelectedDate = null;
                }
                if (EditTrolleybusLastSr2DatePicker.SelectedDate != null)
                {
                    trolleybus.lastSr2Date = EditTrolleybusLastSr2DatePicker.SelectedDate.Value.ToLocalTime();
                    EditTrolleybusLastSr2DatePicker.SelectedDate = null;
                }
                if (EditTrolleybusTypeComboBox.SelectedItem != null)
                {
                    trolleybus.type = EditTrolleybusTypeComboBox.SelectedValue.ToString()!;
                    EditTrolleybusTypeComboBox.SelectedItem = null;
                }
                if (To2PassedYesRadio.IsChecked == true)
                {
                    trolleybus.nextMonthTo2 = true;
                }
                else if (To2PassedNoRadio.IsChecked == true)
                {
                    trolleybus.nextMonthTo2 = false;
                }
                if (InRepairYesRadio.IsChecked == true)
                {
                    trolleybus.inRepair = true;
                }
                else if (InRepairNoRadio.IsChecked == true)
                {
                    trolleybus.inRepair = false;
                }

                var update = Builders<Trolleybus>.Update.Combine(
                    Builders<Trolleybus>.Update.Set(tb => tb.tailNumber, trolleybus.tailNumber),
                    Builders<Trolleybus>.Update.Set(tb => tb.inventoryNumber, trolleybus.inventoryNumber),
                    Builders<Trolleybus>.Update.Set(tb => tb.monthMileage, trolleybus.monthMileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.to2Mileage, trolleybus.to2Mileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.sr2Mileage, trolleybus.sr2Mileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.generalMileage, trolleybus.generalMileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.startDate, trolleybus.startDate),
                    Builders<Trolleybus>.Update.Set(tb => tb.lastTo2Date, trolleybus.lastTo2Date),
                    Builders<Trolleybus>.Update.Set(tb => tb.lastSr2Date, trolleybus.lastSr2Date),
                    Builders<Trolleybus>.Update.Set(tb => tb.lastEditDate, DateTime.Now),
                    Builders<Trolleybus>.Update.Set(tb => tb.type, trolleybus.type),
                    Builders<Trolleybus>.Update.Set(tb => tb.nextMonthTo2, trolleybus.nextMonthTo2),
                    Builders<Trolleybus>.Update.Set(tb => tb.inRepair, trolleybus.inRepair)
                    );

                var returned = await _dbContext.Trolleybuses.FindOneAndUpdateAsync(
                    Builders<Trolleybus>.Filter.Eq(tb => tb.id, id),
                    update,
                    new FindOneAndUpdateOptions<Trolleybus> { ReturnDocument = ReturnDocument.After, IsUpsert = false });

                var info = TrolleybusInfoToContext();
                MessageBox.Show(
                           $"Інформацію про тролейбус борт.№{trolleybus.tailNumber} типу {trolleybus.type} оновлено.\n" +
                           $"Для перевірки використовуйте вкладку \"Інфо та редагування\".",
                           "Інформацію оновлено!",
                           MessageBoxButton.OK,
                           MessageBoxImage.Information
                           );
                EditTrolleybusInfoPanel.DataContext = info;
                EditingGrid.Visibility = Visibility.Hidden;
                EditTrolleybusDeleteButton.Visibility = Visibility.Hidden;
                EditTrolleybusInfoPanel.Visibility = Visibility.Hidden;
                EditTrolleybusAllowEditingButton.Visibility = Visibility.Hidden;
                InRepairYesRadio.IsChecked = false;
                InRepairNoRadio.IsChecked = false;
                To2PassedYesRadio.IsChecked = false;
                To2PassedNoRadio.IsChecked = false;

                if (DataContext is MainViewModel viewModel)
                {
                    await viewModel.LoadTrolleybusesAsync();
                    await viewModel.LoadTrolleybusesNumbersAsync();
                }
            }
            catch (InvalidOperationException)
            {
                MessageBox.Show(
                    "Тролейбуса з таким бортовим номером не існує.\n" +
                    "Введіть правильний бортовий номер або виберіть його зі списку.",
                    "Тролейбусу не існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
            }


        }
        private void EditTrolleybusExitButton_Click(object sender, RoutedEventArgs e)
        {
            EditingGrid.Visibility = Visibility.Collapsed;
            EditTrolleybusInfoPanel.Visibility = Visibility.Collapsed;
            EditTrolleybusAllowEditingButton.Visibility = Visibility.Collapsed;
            EditTrolleybusDeleteButton.Visibility = Visibility.Collapsed;
        }
        private async void EditTrolleybusDeleteButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null ?
                FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                if (trolleybus is Trolleybus selectedTrolleybus)
                {
                    MessageBoxResult result_ = MessageBox.Show(
                        $"Точно бажаєте видалити тролейбус борт.№ {selectedTrolleybus.tailNumber}?",
                        "Підтвердіть видалення!",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);
                    if (result_ == MessageBoxResult.No) { return; }
                    var filter = Builders<Trolleybus>.Filter.Eq(t => t.tailNumber, selectedTrolleybus.tailNumber);
                    var result = await _dbContext.Trolleybuses.DeleteOneAsync(filter);

                    if (result.DeletedCount > 0)
                    {
                        var itemToRemove = Trolleybuses.FirstOrDefault(t => t.tailNumber == selectedTrolleybus.tailNumber);
                        if (itemToRemove != null)
                        {
                            Trolleybuses.Remove(itemToRemove);
                        }

                        EditingGrid.Visibility = Visibility.Hidden;
                        EditTrolleybusDeleteButton.Visibility = Visibility.Hidden;
                        EditTrolleybusInfoPanel.Visibility = Visibility.Hidden;
                        EditTrolleybusAllowEditingButton.Visibility = Visibility.Hidden;

                        if (DataContext is MainViewModel viewModel)
                        {
                            await viewModel.LoadTrolleybusesAsync();
                            await viewModel.LoadTrolleybusesNumbersAsync();
                        }

                        MessageBox.Show(
                            $"Тролейбус із бортовим номером {selectedTrolleybus.tailNumber} успішно видалено.",
                            "Тролейбус видалено!",
                            MessageBoxButton.OK,
                            MessageBoxImage.Information);
                    }
                    else
                    {
                        MessageBox.Show(
                            $"Тролейбус із бортовим номером {selectedTrolleybus.tailNumber} не знайдено.",
                            "Тролейбус не знайдено!",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                    }
                }
                else
                {
                    MessageBox.Show(
                        "Оберіть тролейбус для видалення.",
                        "Помилка!", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
            catch (InvalidOperationException)
            {
                MessageBox.Show(
                    "Тролейбуса з таким бортовим номером не існує.\n" +
                    "Введіть правильний бортовий номер або виберіть його зі списку.",
                    "Тролейбусу не існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );
            }

        }
        private void AddMileageChooseTrolleybusOkButton_Click(object sender, RoutedEventArgs e)
        {
            AddMileageTrolleybusInfoPanel.Visibility = Visibility.Hidden;
            AddMileageGrid.Visibility = Visibility.Hidden;
            var info = TrolleybusInfoToContext();

            if (info != null)
            {
                AddMileageTrolleybusInfoPanel.DataContext = info;
                AddMileageTrolleybusInfoPanel.Visibility = Visibility.Visible;
                AddMileageGrid.Visibility = Visibility.Visible;
                AddMileagePerMonthTextbox.Text = string.Empty;
                CalculatedMileageInfoTextbox.Text = string.Empty;
                CalculatedMileageInfoTextbox.Visibility = Visibility.Hidden;
            }
        }
        private void AddMileageCalculateButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null ?
                   FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                   FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                double mileage = string.IsNullOrEmpty(AddMileagePerMonthTextbox.Text.Trim()) ? 0 : Convert.ToDouble(AddMileagePerMonthTextbox.Text.Trim().Replace('.', ','));
                double dh = mileage + trolleybus.generalMileage;
                string info = $"Пробіг за місяць: {mileage.ToString("0.0").Replace('.', ',')} км" +
                    $"\nПробіг між ТО-2: {(Math.Floor((mileage + trolleybus.to2Mileage) * 10) / 10).ToString("0.0").Replace('.', ',')} км" +
                    $"\nПробіг між СР-2: {(Math.Floor((mileage + trolleybus.sr2Mileage) * 10) / 10).ToString("0.0").Replace('.', ',')} км" +
                    $"\nПробіг загальний: {(Math.Floor((mileage + trolleybus.generalMileage) * 10) / 10).ToString("0.0").Replace('.', ',')} км";
                CalculatedMileageInfoTextbox.Text = info;
                CalculatedMileageInfoTextbox.Visibility = Visibility.Visible;
            }
            catch (InvalidOperationException)
            {
                MessageBox.Show(
                    "Тролейбуса з таким бортовим номером не існує.\n" +
                    "Введіть правильний бортовий номер або виберіть його зі списку.",
                    "Тролейбусу не існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );

            }

        }
        private async void AddMileageSaveButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null ?
                 FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                 FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                double mileage = string.IsNullOrEmpty(AddMileagePerMonthTextbox.Text.Trim()) ? 0 : Convert.ToDouble(AddMileagePerMonthTextbox.Text.Trim().Replace('.', ','));
                if (mileage != 0)
                {
                    var update = Builders<Trolleybus>.Update.Combine(
                    Builders<Trolleybus>.Update.Set(tb => tb.monthMileage, mileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.to2Mileage, Math.Floor((mileage + trolleybus.to2Mileage) * 10) / 10),
                    Builders<Trolleybus>.Update.Set(tb => tb.sr2Mileage, Math.Floor((mileage + trolleybus.sr2Mileage) * 10) / 10),
                    Builders<Trolleybus>.Update.Set(tb => tb.generalMileage, Math.Floor((mileage + trolleybus.generalMileage) * 10) / 10),
                    Builders<Trolleybus>.Update.Set(tb => tb.lastEditDate, DateTime.Now)
                    );

                    await _dbContext.Trolleybuses.FindOneAndUpdateAsync(
                        Builders<Trolleybus>.Filter.Eq(tb => tb.id, trolleybus.id),
                        update);
                }
                AddMileageGrid.Visibility = Visibility.Hidden;
                CalculatedMileageInfoTextbox.Visibility = Visibility.Hidden;
                TrolleybusInfoToContext();
                AddMileageTrolleybusInfoPanel.Visibility = Visibility.Visible;
            }
            catch (InvalidOperationException)
            {
                MessageBox.Show(
                    "Тролейбуса з таким бортовим номером не існує.\n" +
                    "Введіть правильний бортовий номер або виберіть його зі списку.",
                    "Тролейбусу не існує!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning
                );

            }

        }
        private void AddMileageExitButton_Click(object sender, RoutedEventArgs e)
        {
            AddMileageGrid.Visibility = Visibility.Hidden;
            AddMileageTrolleybusInfoPanel.Visibility = Visibility.Hidden;
        }
        private void GeneralMileageExportButton_Click(object sender, RoutedEventArgs e)
        {
            ExcelUtility.ExportToExcel(Trolleybuses, ExcelExportFileName);
        }
        private void GeneralMileageDisplayButton_Click(object sender, RoutedEventArgs e)
        {

            if (DisplayMonthComboBox.SelectedItem != null && DisplayYearComboBox.SelectedItem != null)
            {
                string selectedMonth = ((ComboBoxItem)DisplayMonthComboBox.SelectedItem).Tag.ToString()!;
                string selectedYear = DisplayYearComboBox.SelectedItem.ToString()!;
                string selectedPeriod = $"{selectedMonth}.{selectedYear}";
                ExcelUtility.DisplayOnScreenFromExcel(TrolleybusCollection, ExcelExportAddingFileName, selectedPeriod);
                if (TrolleybusCollection.Count > 0)
                {
                    GeneralMileageDataGrid.Visibility = Visibility.Collapsed;
                    GeneralMileageDisplayOnScreenGrid.Visibility = Visibility.Visible;
                    GeneralMileageDisplayTextBlock.Text = $"Пробіги за {selectedPeriod}";
                }

                if (GeneralMileageDataGridContent.Items.Count > 0)
                {
                    GeneralMileageDataGridContent.ScrollIntoView(GeneralMileageDataGridContent.Items[0]);
                }
            }
            else
            {
                MessageBox.Show(
                    "Оберіть місяць і рік.",
                    "Період не обрано!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
        private async void GeneralMileageAddToFileButton_Click(object sender, RoutedEventArgs e)
        {
            if ((AddToFileMonthComboBox.SelectedItem as ComboBoxItem)?.Content != null && AddToFileYearComboBox.SelectedItem != null)
            {
                if (DataContext is MainViewModel viewModel)
                {
                    await viewModel.LoadTrolleybusesAsync();
                    await viewModel.LoadTrolleybusesNumbersAsync();
                }
                ExcelUtility.ExportAddingToExcel(Trolleybuses, TrolleybusesTailNumbersList, ExcelExportAddingFileName,
                    Convert.ToString(AddToFileYearComboBox.SelectedItem)!,
                    Convert.ToString((AddToFileMonthComboBox.SelectedItem as ComboBoxItem)?.Content)!);
            }
            else
            {
                MessageBox.Show(
                    "Оберіть місяць і рік.",
                    "Період не обрано!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
        private async void GeneralMileageButton_Click(object sender, RoutedEventArgs e)
        {
            if (DataContext is MainViewModel viewModel)
            {
                await viewModel.LoadTrolleybusesAsync();
            }
            GeneralMileageDisplayOnScreenGrid.Visibility = Visibility.Collapsed;
            GeneralMileageDataGrid.Visibility = Visibility.Visible;
        }
        private async void ReloadButton_Click(object sender, RoutedEventArgs e)
        {
            if (DataContext is MainViewModel viewModel)
            {
                await viewModel.LoadTrolleybusesAsync();
            }
            GeneralMileageDataGridContent.UpdateLayout();
            GeneralMileageDataGrid.Visibility = Visibility.Visible;
            GeneralMileageDisplayOnScreenGrid.Visibility = Visibility.Collapsed;

            if (GeneralMileageDataGridContent.Items.Count > 0)
            {
                GeneralMileageDataGridContent.ScrollIntoView(GeneralMileageDataGridContent.Items[0]);
            }
        }
        private void GeneralMileageDataGrid_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = (e.Row.GetIndex() + 1).ToString();

        }
        private async void GeneralMileageImportButton_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();

            openFileDialog.Filter = "Excel Files|*.xlsx;*.xls|All Files|*.*";

            openFileDialog.InitialDirectory = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                 "Downloads");

            if (openFileDialog.ShowDialog() == true)
            {
                if (DataContext is MainViewModel viewModel)
                {
                    await viewModel.LoadTrolleybusesAsync();
                }

                string filePath = openFileDialog.FileName;
                Utility.GetTrolleybusDataFromDB(Trolleybuses, TrolleybusCollection);
                ExcelUtility.ImportMileageFromExcel(TrolleybusCollection, filePath);
                MessageBox.Show(
                   @$"Пробіг з файлу {System.IO.Path.GetFileName(filePath)} імпортовано." +
                   $"\nДля збереження в базу даних натисніть кнопку \"Зберегти\"",
                   "Пробіг пораховано!",
                   MessageBoxButton.OK,
                   MessageBoxImage.Information);

                GeneralMileageDisplayOnScreenGrid.Visibility = Visibility.Visible;
                GeneralMileageImportSaveButton.Visibility = Visibility.Visible;
                GeneralMileageDataGrid.Visibility = Visibility.Collapsed;
                GeneralMileageDisplayTextBlock.Text = $"Пробіг з даними з файлу {System.IO.Path.GetFileName(filePath)}";
            }
        }
        private async void GeneralMileageImportSaveButton_Click(object sender, RoutedEventArgs e)
        {
            int count = 0;
            foreach (var tr in TrolleybusCollection)
            {
                var update = Builders<Trolleybus>.Update.Combine(
                    Builders<Trolleybus>.Update.Set(tb => tb.monthMileage, tr.monthMileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.to2Mileage, tr.to2Mileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.sr2Mileage, tr.sr2Mileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.generalMileage, tr.generalMileage),
                    Builders<Trolleybus>.Update.Set(tb => tb.lastEditDate, DateTime.Now)
                    );

                var returned = await _dbContext.Trolleybuses.FindOneAndUpdateAsync(
                    Builders<Trolleybus>.Filter.Eq(tb => tb.tailNumber, tr.tailNumber),
                    update,
                    new FindOneAndUpdateOptions<Trolleybus> { ReturnDocument = ReturnDocument.After, IsUpsert = false });
                count++;
            }
            GeneralMileageDataGrid.Visibility = Visibility.Visible;
            GeneralMileageDisplayOnScreenGrid.Visibility = Visibility.Collapsed;
            GeneralMileageImportSaveButton.Visibility = Visibility.Collapsed;
            MessageBox.Show(
                $"Дані в базі даних оновлено.\n" +
                $"Змінено пробіги {count} тролейбусів.\n" +
                $"Для збереження у файл натисність \"Експортувати пробіги\" або \"Додати у файл\"",
                "Дані оновлено!",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        private async void TabControl_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (e.Source is not TabControl tabControl ||
                    tabControl.SelectedItem is not TabItem selectedTab)
                return;

            if (DataContext is not MainViewModel viewModel)
                return;

            if (selectedTab.Name == "To2CalculateTab")
            {
                if (!viewModel.IsTo2Calculated)
                {
                    await viewModel.LoadTrolleybusesAsync();
                    Utility.GetTrolleybusDataFromDB(
                        viewModel.Trolleybuses,
                        viewModel.TrolleybusCollection);

                    Utility.ChooseTo2TrueTrolleybuses(viewModel.TrolleybusCollection);
                }

                ChooseTrolleybuses.Visibility = Visibility.Collapsed;
                return;
            }

            await viewModel.LoadTrolleybusTypesAsync();
            await viewModel.LoadTrolleybusTypeNamesAsync();
            await viewModel.LoadTrolleybusesAsync();
            await viewModel.LoadTrolleybusesNumbersAsync();
        }
        private void AddToFileMonthComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (AddToFileMonthComboBox.SelectedItem != null)
            {
                var selectedMonth = (ComboBoxItem)AddToFileMonthComboBox.SelectedItem;
                Console.WriteLine($"Вибраний місяць: {selectedMonth.Content}");
            }
        }
        private void AddToFileYearComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (AddToFileYearComboBox.SelectedItem != null)
            {
                Console.WriteLine($"Вибраний рік: {AddToFileYearComboBox.SelectedItem}");
            }
        }
        private void DisplayMonthComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (AddToFileMonthComboBox.SelectedItem != null)
            {
                var selectedMonth = (ComboBoxItem)DisplayMonthComboBox.SelectedItem;
                Console.WriteLine($"Вибраний місяць: {selectedMonth.Content}");
            }
        }
        private void DisplayYearComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (DisplayYearComboBox.SelectedItem != null)
            {
                Console.WriteLine($"Вибраний рік: {DisplayYearComboBox.SelectedItem}");
            }
        }
        private void AddYearMileageComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (AddYearMileageComboBox.SelectedItem != null)
            {
                Console.WriteLine($"Вибраний рік: {DisplayYearComboBox.SelectedItem}");
            }
        }
        private void EditTrolleybusChooseTrolleybusCombobox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (sender is ComboBox cb && cb.SelectedItem != null)
            {
                cb.Text = cb.SelectedItem.ToString();
            }
        }
        private void To2ChooseFileButton_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();

            openFileDialog.Filter = "Excel Files|*.xlsx;*.xls|All Files|*.*";

            openFileDialog.InitialDirectory = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                 "Downloads");

            if (openFileDialog.ShowDialog() == true)
            {
                to2ChooseFilePath = openFileDialog.FileName;
                To2FileNameTextbox.Text = System.IO.Path.GetFileName(to2ChooseFilePath);
                To2CalculateButton.IsEnabled = true;
            }
        }
        private async void To2CalculateButton_Click(object sender, RoutedEventArgs e)
        {
            To2DataGridTextColumnHeader.Header = ExcelUtility.GetDatefromImportingExcel(to2ChooseFilePath);
            if (DataContext is MainViewModel viewModel)
            {
                await viewModel.LoadTrolleybusesAsync();
                viewModel.IsTo2Calculated = true;
            }
            Utility.GetTrolleybusDataFromDB(Trolleybuses, TrolleybusCollection);
            ExcelUtility.ImportMileageFromExcel(TrolleybusCollection, to2ChooseFilePath);
            Utility.ChooseTo2Trolleybuses(TrolleybusCollection);
            To2ToFileButton.IsEnabled = true;
            To2SaveButton.IsEnabled = true;
            To2Textblock.Text = "Оберіть тролейбуси для проходження ТО-2: ";
            MarkTrolleybuses.Visibility = Visibility.Collapsed;
            To2DateColumn.Visibility = Visibility.Visible;
            ChooseTrolleybuses.Visibility = Visibility.Visible;
        }
        private async void TypeAddButton_Click(object sender, RoutedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(NewTypeTextbox.Text))
            {
                if (await _viewModel.IsTrolleybusTypeExists(NewTypeTextbox.Text))
                {
                    MessageBox.Show("Такий тип тролейбуса вже існує. \nПеревірте написання та спробуйте знову.",
                        "Такий тип вже існує!",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }
                var type = new TrolleybusType(NewTypeTextbox.Text);
                await _dbContext.TrolleybusTypes.InsertOneAsync(type);
                MessageBox.Show(
                  $"Додано тип {type.typeName}.",
                  "Новий тип успішно додано!",
                  MessageBoxButton.OK,
                  MessageBoxImage.Information
                  );
                NewTypeTextbox.Clear();
                await _viewModel.LoadTrolleybusTypesAsync();

            }
            else
            {
                MessageBox.Show(
                  $"Поле введення порожнє.\nВведіть назву типу для додавання.",
                  "Назву не введено!",
                  MessageBoxButton.OK,
                  MessageBoxImage.Information
                  );
            }

        }
        private void To2ToFileButton_Click(object sender, RoutedEventArgs e)
        {
            ExcelUtility.To2SaveToExcel(To2CalculateDatagrid.ItemsSource.Cast<TrolleybusData>().ToList(), Trolleybuses,
                to2ExportFilePath, ExcelUtility.GetDatefromImportingExcel(to2ChooseFilePath));
        }
        private async void To2SaveButton_Click(object sender, RoutedEventArgs e)
        {

            var selected = To2CalculateDatagrid.ItemsSource
                     .Cast<TrolleybusData>()
                     .Where(tb => tb.nextMonthTo2)
                     .ToList();

            foreach (var tr in selected)
            {
                var filter = Builders<Trolleybus>.Filter.Eq("tailNumber", tr.tailNumber);
                var update = Builders<Trolleybus>.Update.Set("nextMonthTo2", true);
                await _dbContext.Trolleybuses.UpdateOneAsync(filter, update);
                if (DataContext is MainViewModel viewModel)
                {
                    viewModel.IsTo2Calculated = false;
                    await viewModel.LoadTrolleybusesAsync();

                }
            }

            MessageBox.Show(
                "Для обраних тролейбусів позначено, що вони підуть на ТО-2 в наступному місяці.",
                "Готово",
                MessageBoxButton.OK,
                MessageBoxImage.Information);

        }
        private async void To2ExitButton_Click(object sender, RoutedEventArgs e)
        {
            To2SaveButton.IsEnabled = false;
            To2ToFileButton.IsEnabled = false;
            Utility.GetTrolleybusDataFromDB(Trolleybuses, TrolleybusCollection);
            ChooseTo2TrueTrolleybuses(TrolleybusCollection);
            To2Textblock.Text = "Список тролейбусів для проходження ТО-2 в поточному місяці: ";
            To2DataGridTextColumnHeader.Header = "Пробіг між ТО-2";
            ChooseTrolleybuses.Visibility = Visibility.Collapsed;
            MarkTrolleybuses.Visibility = Visibility.Visible;
            To2DateColumn.Visibility = Visibility.Collapsed;
            if (DataContext is MainViewModel viewModel)
            {
                viewModel.IsTo2Calculated = false;
                await viewModel.LoadTrolleybusesAsync();

            }
        }
        private void AddMileageChooseTrolleybusCombobox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                if (AddMileageChooseTrolleybusOkButton.IsEnabled)
                {
                    AddMileageChooseTrolleybusOkButton.RaiseEvent(
                        new RoutedEventArgs(Button.ClickEvent));
                }

                e.Handled = true;
            }
        }
        private void EditTrolleybusChooseTrolleybusCombobox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                if (EditTrolleybusChooseTrolleybusOkButton.IsEnabled)
                {
                    EditTrolleybusChooseTrolleybusOkButton.RaiseEvent(
                        new RoutedEventArgs(Button.ClickEvent));
                }

                e.Handled = true;
            }
        }
        private async void MarkTo2Button_Click(object sender, RoutedEventArgs e)
        {
            if (To2CalculateDatagrid.SelectedItem is not TrolleybusData selected)
                return;

            var window = new To2MarkWindow
            {
                Owner = this
            };

            if (window.ShowDialog() == true)
            {
                var filter = Builders<Trolleybus>.Filter.Eq(t => t.tailNumber, selected.tailNumber);

                var update = Builders<Trolleybus>.Update
                    .Set(t => t.nextMonthTo2, false)
                    .Set(t => t.to2Mileage, window.AfterTo2Mileage)
                    .Set(t => t.lastTo2Date, window.SelectedTo2Date)
                    .Set(t => t.lastEditDate, DateTime.Now);

                await _dbContext.Trolleybuses.UpdateOneAsync(filter, update);

                await _viewModel.LoadTrolleybusesAsync();
            }
        }
        private async void GeneralMileageYearToFileButton_Click(object sender, RoutedEventArgs e)
        {
            if (AddYearMileageComboBox.SelectedItem != null)
            {
                if (DataContext is MainViewModel viewModel)
                {
                    await viewModel.LoadTrolleybusesAsync();
                    await viewModel.LoadTrolleybusesNumbersAsync();
                }
                ExcelUtility.AddYearTotalMileageColumn(ExcelExportAddingFileName,
                    Convert.ToString(AddYearMileageComboBox.SelectedItem)!);
            }
            else
            {
                MessageBox.Show(
                    "Оберіть рік для підрахунку пробігу.",
                    "Рік не обрано!",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
    }

}


//string filePath = @"C:\Users\user\Documents\Пробіги\Пробіг загальний.xlsx";
//using (var workbook = new XLWorkbook(filePath))
//{
//    var worksheet = workbook.Worksheet(1);
//    int row = 3; // Починаємо з другого рядка (перший — заголовки)

//    var newTrolleybuses = new List<Trolleybus>();

//    while (!worksheet.Cell(row, 1).IsEmpty())
//    {
//        try
//        {
//            var trolleybus = new Trolleybus(
//                 worksheet.Cell(row, 3).GetValue<int>(),
//                 worksheet.Cell(row, 2).GetValue<string>(),
//                 DateTime.Parse(worksheet.Cell(row, 5).GetValue<string>()).ToLocalTime(),
//                 worksheet.Cell(row, 16).GetValue<double>(),
//                 worksheet.Cell(row, 17).GetValue<double>(),
//                 worksheet.Cell(row, 18).GetValue<double>(),
//                 worksheet.Cell(row, 19).GetValue<double>(),
//                 DateTime.Parse(worksheet.Cell(row, 6).GetValue<string>()).ToLocalTime(),
//                 DateTime.Parse(worksheet.Cell(row, 7).GetValue<string>()).ToLocalTime(),
//                 worksheet.Cell(row, 4).GetValue<string>());

//            newTrolleybuses.Add(trolleybus);
//        }
//        catch (Exception ex)
//        {
//            Console.WriteLine($"Помилка у рядку {row}: {ex.Message}");
//        }

//        row++;
//    }

//    if (newTrolleybuses.Count > 0)
//    {
//        // Видаляємо старі дані
//        await _dbContext.Trolleybuses.DeleteManyAsync(_ => true);


//        // Додаємо нові екземпляри
//        await _dbContext.Trolleybuses.InsertManyAsync(newTrolleybuses);
//    }
//}