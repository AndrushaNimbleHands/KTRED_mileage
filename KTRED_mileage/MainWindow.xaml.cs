using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.EntityFrameworkCore;
using Microsoft.Win32;
using MongoDB.Driver;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using static KTRED_mileage.Utility;
using W = DocumentFormat.OpenXml.Wordprocessing;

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
        private List<TyreFilterResult> _allTyreFilterData = new();
        private List<TyreFilterResult> _filteredTyreData = new();
        private bool _tyreFilterLoaded = false;
        private bool _tyreFilterLoading = false;
        private static readonly CultureInfo TyreFilterCulture =
        new CultureInfo("uk-UA");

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
            UpdateTyreBlocksVisibility(false);
            SetTyreEditMode(false);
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

            if (selectedTab.Name == "TyreFilterTab")
            {
                if (!_tyreFilterLoaded)
                {
                    await LoadTyreFilterDataAsync();
                }

                return;
            }

            await viewModel.LoadTrolleybusTypesAsync();
            await viewModel.LoadTrolleybusTypeNamesAsync();
            await viewModel.LoadTrolleybusesAsync();
            await viewModel.LoadTrolleybusesNumbersAsync();
        }
        public Trolleybus FindTrolleybus(int tailNumber)
        {
            var trolleybus = Trolleybuses.First(tb => tb.tailNumber == tailNumber);
            return trolleybus;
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
                        NewTrolleybusStartDatePicker.SelectedDate!.Value.ToLocalTime(),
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
        private void NewTrolleybusInventoryNumberTextbox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            NewTrolleybusInventoryNumberTextbox.Foreground = new SolidColorBrush(Colors.Black);
        }
        private void NewTrolleybusTailNumberTextbox_PreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            e.Handled = !Regex.IsMatch(e.Text, "^[0-9]+$");
            NewTrolleybusTailNumberTextbox.Foreground = new SolidColorBrush(Colors.Black);
        }
        private object TrolleybusInfoToContext()
        {
            object context = null;
            try
            {
                var trolleybus = EditTrolleybusChooseTrolleybusCombobox.SelectedItem != null  ?
                     FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.SelectedItem)) :
                     FindTrolleybus(Convert.ToInt32(EditTrolleybusChooseTrolleybusCombobox.Text));
                string tyresInfo = _viewModel.GetInstalledTyresInfoFromCache(trolleybus.tailNumber.ToString());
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
                    LastSr2Date = trolleybus.lastSr2Date.ToLocalTime().ToString("dd.MM.yyyy"),
                    InstalledTyresInfo = tyresInfo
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
        private void GeneralMileageDataGrid_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            e.Row.Header = (e.Row.GetIndex() + 1).ToString();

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
        private async void AddMileageChooseTrolleybusOkButton_Click(object sender, RoutedEventArgs e)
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

            if (DataContext is MainViewModel viewModel)
            {
                await viewModel.LoadTrolleybusesAsync();
                await viewModel.LoadTrolleybusesNumbersAsync();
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
        private void AddMileageExitButton_Click(object sender, RoutedEventArgs e)
        {
            AddMileageGrid.Visibility = Visibility.Hidden;
            AddMileageTrolleybusInfoPanel.Visibility = Visibility.Hidden;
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
            Utility.GetTrolleybusDataFromDB(Trolleybuses, TrolleybusCollection);

            ChooseTo2TrueTrolleybuses(TrolleybusCollection);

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
        private void UpdateTyreBlocksVisibility(bool hasTyre)
        {
            var visibility = hasTyre ? Visibility.Visible : Visibility.Collapsed;

            TyreInfoBorder.Visibility = visibility;
            TyreLastOperationBorder.Visibility = visibility;
            TyreNewOperationBorder.Visibility = visibility;
        }
        private void SetTyreEditMode(bool isEditMode)
        {
            TyreEditBorder.Visibility = isEditMode ? Visibility.Visible : Visibility.Collapsed;
            TyreHistoryBorder.Visibility = isEditMode ? Visibility.Visible : Visibility.Collapsed;

            TyreInfoBorder.Visibility = isEditMode ? Visibility.Collapsed : (_viewModel.SelectedTyre != null ? Visibility.Visible : Visibility.Collapsed);
            TyreLastOperationBorder.Visibility = isEditMode ? Visibility.Collapsed : (_viewModel.SelectedTyre != null ? Visibility.Visible : Visibility.Collapsed);
            TyreNewOperationBorder.Visibility = isEditMode ? Visibility.Collapsed : (_viewModel.SelectedTyre != null ? Visibility.Visible : Visibility.Collapsed);
        }
        private async Task<bool> ValidateCurrentTyreOperation()
        {
            if (_viewModel.SelectedTyre == null)
            {
                MessageBox.Show(
                    "Спочатку знайдіть шину.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            bool hasAnyOperations = _viewModel.TyreOperations != null && _viewModel.TyreOperations.Count > 0;

            bool isCloseOnly =
                string.IsNullOrWhiteSpace(_viewModel.CurrentTyreOperation.trolleybusInventoryNumber) &&
                string.IsNullOrWhiteSpace(_viewModel.CurrentTyreOperation.installPosition) &&
                _viewModel.CurrentTyreOperation.installDate == null;

            if (hasAnyOperations && _viewModel.CurrentTyreOperation.removeDate == null)
            {
                MessageBox.Show(
                    "Вкажіть дату зняття.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (hasAnyOperations && !_viewModel.HasPendingTechnicalOperation)
            {
                if (_viewModel.CurrentTyreOperation.mileagePeriod == null || _viewModel.CurrentTyreOperation.mileagePeriod < 0)
                {
                    MessageBox.Show(
                        "Вкажіть коректний пробіг за період.",
                        "Увага",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }
            }
            else
            {
                if (_viewModel.CurrentTyreOperation.mileagePeriod != null && _viewModel.CurrentTyreOperation.mileagePeriod < 0)
                {
                    MessageBox.Show(
                        "Вкажіть коректний пробіг за період.",
                        "Увага",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }
            }

            if (isCloseOnly)
                return true;

            if (string.IsNullOrWhiteSpace(_viewModel.CurrentTyreOperation.trolleybusInventoryNumber))
            {
                MessageBox.Show(
                    "Вкажіть інвентарний № тролейбуса.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            bool trolleybusExists = await _viewModel.IsTrolleybusTailNumberExistsAsync(
                _viewModel.CurrentTyreOperation.trolleybusInventoryNumber);

            if (!trolleybusExists)
            {
                MessageBox.Show(
                    "Тролейбуса з таким номером не існує в базі даних.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (string.IsNullOrWhiteSpace(_viewModel.CurrentTyreOperation.installPosition))
            {
                MessageBox.Show(
                    "Вкажіть позицію встановлення.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (_viewModel.CurrentTyreOperation.installDate == null)
            {
                MessageBox.Show(
                    "Вкажіть дату поставки.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (hasAnyOperations &&
                _viewModel.CurrentTyreOperation.removeDate != null &&
                _viewModel.CurrentTyreOperation.installDate < _viewModel.CurrentTyreOperation.removeDate)
            {
                MessageBox.Show(
                    "Дата нової поставки не може бути раніше дати зняття.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            return true;
        }
        private bool ValidateTyreBeforeSave()
        {
            if (_viewModel.SelectedTyre == null)
            {
                MessageBox.Show(
                    "Шину не вибрано.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (string.IsNullOrWhiteSpace(_viewModel.SelectedTyre.condition))
            {
                MessageBox.Show(
                    "Поле 'Стан' не може бути порожнім.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            if (string.IsNullOrWhiteSpace(_viewModel.SelectedTyre.size))
            {
                MessageBox.Show(
                    "Поле 'Розмір' не може бути порожнім.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return false;
            }

            return true;
        }
        private async Task<bool> ValidateTyreOperationsBeforeSave()
        {
            var orderedOperations = _viewModel.TyreOperations
                .OrderBy(o => o.rowNo)
                .ToList();

            if (orderedOperations.Count == 0)
                return true;

            bool IsSummaryRow(TyreOperation operation)
            {
                return operation != null
                    && string.IsNullOrWhiteSpace(operation.trolleybusInventoryNumber)
                    && string.IsNullOrWhiteSpace(operation.installPosition)
                    && operation.installDate == null
                    && operation.removeDate == null
                    && operation.mileagePeriod == null
                    && operation.mileageTotal != null
                    && string.IsNullOrWhiteSpace(operation.replacementReason);
            }

            var realOperations = orderedOperations
                .Where(o => !IsSummaryRow(o))
                .OrderBy(o => o.rowNo)
                .ToList();

            if (realOperations.Count == 0)
                return true;

            var lastRealRowNo = realOperations.Last().rowNo;

            foreach (var operation in realOperations)
            {
                if (string.IsNullOrWhiteSpace(operation.trolleybusInventoryNumber))
                {
                    MessageBox.Show(
                        $"У рядку №{operation.rowNo} не вказано бортовий № тролейбуса.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }

                bool trolleybusExists = await _viewModel.IsTrolleybusTailNumberExistsAsync(
                    operation.trolleybusInventoryNumber);

                if (!trolleybusExists)
                {
                    MessageBox.Show(
                        $"У рядку №{operation.rowNo} вказано бортовий номер тролейбуса, якого немає в базі даних.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }

                if (string.IsNullOrWhiteSpace(operation.installPosition))
                {
                    MessageBox.Show(
                        $"У рядку №{operation.rowNo} не вказано позицію встановлення.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }

                if (operation.installDate == null)
                {
                    MessageBox.Show(
                        $"У рядку №{operation.rowNo} не вказано дату поставки.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }

                bool isLastRealOperation = operation.rowNo == lastRealRowNo;

                if (!isLastRealOperation)
                {
                    if (operation.removeDate == null)
                    {
                        MessageBox.Show(
                            $"У рядку №{operation.rowNo} не вказано дату зняття.",
                            "Помилка",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return false;
                    }

                    if (operation.mileagePeriod == null || operation.mileagePeriod < 0)
                    {
                        MessageBox.Show(
                            $"У рядку №{operation.rowNo} вказано некоректний пробіг за період.",
                            "Помилка",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return false;
                    }

                    if (string.IsNullOrWhiteSpace(operation.replacementReason))
                    {
                        MessageBox.Show(
                            $"У рядку №{operation.rowNo} не вказано причину заміни.",
                            "Помилка",
                            MessageBoxButton.OK,
                            MessageBoxImage.Warning);
                        return false;
                    }
                }

                if (operation.removeDate != null && operation.removeDate < operation.installDate)
                {
                    MessageBox.Show(
                        $"У рядку №{operation.rowNo} дата зняття раніше дати поставки.",
                        "Помилка",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return false;
                }
            }

            return true;
        }
        private static bool IsTyreOperationSummaryRow(TyreOperation operation)
        {
            return operation != null
                && string.IsNullOrWhiteSpace(operation.trolleybusInventoryNumber)
                && string.IsNullOrWhiteSpace(operation.installPosition)
                && operation.installDate == null
                && operation.removeDate == null
                && operation.mileagePeriod == null
                && operation.mileageTotal != null
                && string.IsNullOrWhiteSpace(operation.replacementReason);
        }
        private async Task PerformTyreSearchAsync()
        {
            await _viewModel.SearchTyreAsync();

            if (_viewModel.SelectedTyre == null)
            {
                ClearTyreUi();

                MessageBox.Show(
                    "Шину з таким номером не знайдено.",
                    "Пошук",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);

                return;
            }

            UpdateTyreBlocksVisibility(true);
            SetTyreEditMode(false);
        }
        private void ClearTyreUi()
        {
            _viewModel.ClearTyreSelection();
            UpdateTyreBlocksVisibility(false);
            SetTyreEditMode(false);
        }
        private async void TyreSearchButton_Click(object sender, RoutedEventArgs e)
        {
            await PerformTyreSearchAsync();
        }
        private async void TyreReloadButton_Click(object sender, RoutedEventArgs e)
        {
            await PerformTyreSearchAsync();
        }
        private async void TyreSearchNumberTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                await PerformTyreSearchAsync();
            }
        }
        private void OpenTyreEditButton_Click(object sender, RoutedEventArgs e)
        {
            if (_viewModel.SelectedTyre == null)
                return;

            SetTyreEditMode(true);
        }
        private void ClearTyreSelectionButton_Click(object sender, RoutedEventArgs e)
        {
            ClearTyreUi();
        }
        private async void SaveTyreEditButton_Click(object sender, RoutedEventArgs e)
        {
            TyreOperationsDataGrid.CommitEdit();

            if (!ValidateTyreBeforeSave())
                return;

            if (!await ValidateTyreOperationsBeforeSave())
                return;

            await _viewModel.SaveEditedTyreDataAsync();
            await _viewModel.LoadInstalledTyresCacheAsync();

            SetTyreEditMode(false);

            MessageBox.Show(
                "Зміни по шині та її операціях збережено.",
                "Успіх",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        private async void CancelTyreEditButton_Click(object sender, RoutedEventArgs e)
        {
            await _viewModel.SearchTyreAsync();
            SetTyreEditMode(false);
        }
        private async void SaveTyreOperationButton_Click(object sender, RoutedEventArgs e)
        {
            if (!await ValidateCurrentTyreOperation())
                return;

            await _viewModel.SaveCurrentTyreOperationAsync();
            await _viewModel.LoadInstalledTyresCacheAsync();

            MessageBox.Show(
                "Операцію додано.",
                "Успіх",
                MessageBoxButton.OK,
                MessageBoxImage.Information);

            UpdateTyreBlocksVisibility(_viewModel.SelectedTyre != null);
            SetTyreEditMode(false);
        }
        private void ClearTyreOperationFormButton_Click(object sender, RoutedEventArgs e)
        {
            _viewModel.ResetCurrentTyreOperationForm();
        }
        private void TyreOperationsMileagePeriod_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (_viewModel == null)
                return;

            _viewModel.RecalculateAllTyreOperationsTotals();
        }
        private async void DeleteTyreOperationButton_Click(object sender, RoutedEventArgs e)
        {
            if (sender is not Button button)
                return;

            if (button.CommandParameter is not TyreOperation operation)
                return;

            if (IsTyreOperationSummaryRow(operation))
            {
                MessageBox.Show(
                    "Підсумковий рядок не можна видалити окремо.",
                    "Видалення неможливе",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Видалити операцію №{operation.rowNo}?",
                "Підтвердження видалення",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result != MessageBoxResult.Yes)
                return;

            await _dbContext.DeleteTyreOperationAsync(operation.id);

            _viewModel.TyreOperations.Remove(operation);
            EnsureSummaryRowAfterDeletingLastOperation(operation);

            RenumberTyreOperations();
            _viewModel.RecalculateAllTyreOperationsTotals();

            await _viewModel.SaveEditedTyreOperationsAsync();
            await _viewModel.SearchTyreAsync();

            TyreOperationsDataGrid.Items.Refresh();

            MessageBox.Show(
                "Операцію видалено. Загальний пробіг перераховано.",
                "Готово",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        private void EnsureSummaryRowAfterDeletingLastOperation(TyreOperation deletedOperation)
        {
            if (_viewModel.SelectedTyre == null)
                return;

            var realOperations = _viewModel.TyreOperations
                .Where(o => !IsTyreOperationSummaryRow(o))
                .OrderBy(o => o.rowNo)
                .ToList();

            if (realOperations.Count == 0)
                return;

            bool deletedWasAfterAllRemaining =
                deletedOperation.rowNo > realOperations.Max(o => o.rowNo);

            if (!deletedWasAfterAllRemaining)
                return;

            bool alreadyHasSummaryRow = _viewModel.TyreOperations
                .Any(IsTyreOperationSummaryRow);

            if (alreadyHasSummaryRow)
                return;

            var lastRealOperation = realOperations.Last();

            double finalMileage =
                (lastRealOperation.mileageTotal ?? 0) +
                (lastRealOperation.mileagePeriod ?? 0);

            var summaryRow = new TyreOperation
            {
                tyreId = _viewModel.SelectedTyre.id,
                rowNo = lastRealOperation.rowNo + 1,
                trolleybusInventoryNumber = "",
                installPosition = "",
                installDate = null,
                removeDate = null,
                mileagePeriod = null,
                mileageTotal = finalMileage,
                replacementReason = ""
            };

            _viewModel.TyreOperations.Add(summaryRow);
        }
        private void RenumberTyreOperations()
        {
            int rowNo = 1;

            foreach (var operation in _viewModel.TyreOperations
                         .Where(o => !IsTyreOperationSummaryRow(o))
                         .OrderBy(o => o.rowNo)
                         .ToList())
            {
                operation.rowNo = rowNo++;
            }

            var summaryRow = _viewModel.TyreOperations
                .FirstOrDefault(IsTyreOperationSummaryRow);

            if (summaryRow != null)
            {
                summaryRow.rowNo = rowNo;
            }
        }
        private static string GetCellString(IXLCell cell)
        {
            return cell?.GetString()?.Trim() ?? string.Empty;
        }
        private async void OpenTyreAddButton_Click(object sender, RoutedEventArgs e)
        {
            TyreAddBorder.Visibility = Visibility.Visible;
            await PrepareNewTyreFormAsync();
        }
        private void CancelNewTyreButton_Click(object sender, RoutedEventArgs e)
        {
            TyreAddBorder.Visibility = Visibility.Collapsed;

            NewTyreNumberTextBox.Text = string.Empty;
            NewTyreConditionTextBox.Text = string.Empty;
            NewTyreSizeTextBox.Text = string.Empty;
            NewTyreModelTextBox.Text = string.Empty;
            NewTyreSortTextBox.Text = string.Empty;
            NewTyreSerialNumberTextBox.Text = string.Empty;
        }
        private async void SaveNewTyreButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(NewTyreNumberTextBox.Text) ||
                string.IsNullOrWhiteSpace(NewTyreConditionTextBox.Text) ||
                string.IsNullOrWhiteSpace(NewTyreSizeTextBox.Text))
            {
                MessageBox.Show(
                    "Заповніть поля шини.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            string normalizedTyreNumber =
                MainViewModel.NormalizeTyreNumber(NewTyreNumberTextBox.Text);

            bool tyreExists = await _dbContext.TyreExistsAsync(normalizedTyreNumber);

            if (tyreExists)
            {
                MessageBox.Show(
                    $"Шина з номером {normalizedTyreNumber} вже існує.",
                    "Шину не додано",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            var tyre = new Tyre
            {
                number = normalizedTyreNumber,
                condition = NewTyreConditionTextBox.Text.Trim(),
                size = NewTyreSizeTextBox.Text.Trim(),
                model = NewTyreModelTextBox.Text.Trim(),
                sort = NewTyreSortTextBox.Text.Trim(),
                serialNumber = NewTyreSerialNumberTextBox.Text.Trim()
            };

            await _dbContext.AddTyreAsync(tyre);
            await _viewModel.LoadInstalledTyresCacheAsync();
            await PrepareNewTyreFormAsync();

            MessageBox.Show(
                "Шину додано.",
                "Успіх",
                MessageBoxButton.OK,
                MessageBoxImage.Information);

            TyreAddBorder.Visibility = Visibility.Collapsed;

            NewTyreNumberTextBox.Text = "";
            NewTyreConditionTextBox.Text = "";
            NewTyreSizeTextBox.Text = "";
            NewTyreModelTextBox.Text = "";
            NewTyreSortTextBox.Text = "";
            NewTyreSerialNumberTextBox.Text = "";
        }
        private async void DeleteTyreButton_Click(object sender, RoutedEventArgs e)
        {
            var tyre = _viewModel.SelectedTyre;

            if (tyre == null)
            {
                MessageBox.Show(
                    "Спочатку виберіть шину для видалення.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            var confirmation = MessageBox.Show(
                $"Ви дійсно бажаєте видалити шину № {tyre.number}?\n\n" +
                "Разом із шиною будуть видалені всі її операції " +
                "встановлення, зняття та обліку пробігу.\n\n" +
                "Цю дію неможливо скасувати.",
                "Підтвердження видалення",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning,
                MessageBoxResult.No);

            if (confirmation != MessageBoxResult.Yes)
                return;

            DeleteTyreButton.IsEnabled = false;

            try
            {
                // Перевіряємо наявність шини.
                var existingTyre = await _dbContext.Tyres
                    .Find(t => t.id == tyre.id)
                    .FirstOrDefaultAsync();

                if (existingTyre == null)
                {
                    MessageBox.Show(
                        "Шину вже видалено або її не знайдено в базі.",
                        "Інформація",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);

                    return;
                }

                // Видаляємо операції, пов'язані із шиною.
                await _dbContext.TyreOperations.DeleteManyAsync(
                    o => o.tyreId == tyre.id);

                // Видаляємо саму шину.
                var result = await _dbContext.Tyres.DeleteOneAsync(
                    t => t.id == tyre.id);

                if (result.DeletedCount == 0)
                {
                    throw new InvalidOperationException(
                        "Не вдалося видалити шину.");
                }

                // Очищаємо відкриту картку.
                _viewModel.SelectedTyre = null;
                _viewModel.TyreOperations.Clear();

                TyreInfoBorder.Visibility = Visibility.Collapsed;
                TyreLastOperationBorder.Visibility = Visibility.Collapsed;
                TyreEditBorder.Visibility = Visibility.Collapsed;
                TyreHistoryBorder.Visibility = Visibility.Collapsed;
                TyreNewOperationBorder.Visibility = Visibility.Collapsed;

                TyreSearchNumberTextBox.Clear();

                // Оновлюємо кеш встановлених шин.
                await _viewModel.LoadInstalledTyresCacheAsync();

                // Оновлюємо дані вкладки фільтрації.
                _tyreFilterLoaded = false;

                if (TyreFilterTab.IsSelected)
                {
                    await LoadTyreFilterDataAsync();
                }

                MessageBox.Show(
                    $"Шину № {tyre.number} та всі її операції успішно видалено.",
                    "Видалення завершено",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Помилка під час видалення шини:\n{ex.Message}",
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                DeleteTyreButton.IsEnabled = true;
            }
        }
        private void ClearTyreExportNumbersButton_Click(object sender, RoutedEventArgs e)
        {
            TyreExportNumbersTextBox.Text = string.Empty;
        }
        private async void ExportTyresToWordButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SetTyreExportBusyState(true, "Триває оновлення вибраних карток шин...");

                var result = await _viewModel.ExportTyresToWordAsync();

                string folderPath = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "Картки врахування шин");

                var openFolder = MessageBox.Show(
                    result + "\n\nВідкрити папку з шинами?",
                    "Готово",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question);

                if (openFolder == MessageBoxResult.Yes)
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = folderPath,
                        UseShellExecute = true
                    });
                }
            }
            catch (IOException)
            {
                MessageBox.Show(
                    "Не вдалося зберегти файл Word.\nЗакрийте відкритий файл і повторіть спробу.",
                    "Файл зайнятий",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                SetTyreExportBusyState(false);
            }
        }
        private async void ExportAllTyresToWordButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                SetTyreExportBusyState(true, "Триває оновлення всіх карток шин...");

                var result = await _viewModel.ExportAllTyresToWordAsync();

                string folderPath = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "Картки врахування шин");

                var openFolder = MessageBox.Show(
                    result + "\n\nВідкрити папку з шинами?",
                    "Готово",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question);

                if (openFolder == MessageBoxResult.Yes)
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = folderPath,
                        UseShellExecute = true
                    });
                }
            }
            catch (IOException)
            {
                MessageBox.Show(
                    "Не вдалося зберегти файл Word.\nЗакрийте відкритий файл і повторіть спробу.",
                    "Файл зайнятий",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                SetTyreExportBusyState(false);
            }
        }
        private async void TyreAnalyticsButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var tyres = await _dbContext.Tyres.Find(_ => true).ToListAsync();
                var operations = await _dbContext.TyreOperations.Find(_ => true).ToListAsync();

                int upTo60 = 0, upTo60Active = 0;
                int from60To80 = 0, from60To80Active = 0;
                int from80To100 = 0, from80To100Active = 0;
                int above100 = 0, above100Active = 0;
                int withoutMileage = 0, withoutMileageActive = 0;
                int scrapCount = 0;

                foreach (var tyre in tyres)
                {
                    if (IsTyreScrap(tyre))
                    {
                        scrapCount++;
                        continue;
                    }

                    var tyreOperations = operations
                        .Where(o => o.tyreId == tyre.id)
                        .OrderBy(o => o.rowNo)
                        .ToList();

                    bool isCurrentlyInstalled = IsTyreCurrentlyInstalled(tyreOperations);

                    if (tyreOperations.Count == 0)
                    {
                        withoutMileage++;

                        if (isCurrentlyInstalled)
                            withoutMileageActive++;

                        continue;
                    }

                    double? totalMileage = GetTyreCurrentTotalMileage(tyreOperations);

                    if (totalMileage == null)
                    {
                        withoutMileage++;

                        if (isCurrentlyInstalled)
                            withoutMileageActive++;

                        continue;
                    }

                    if (totalMileage < 60000)
                    {
                        upTo60++;

                        if (isCurrentlyInstalled)
                            upTo60Active++;
                    }
                    else if (totalMileage < 80000)
                    {
                        from60To80++;

                        if (isCurrentlyInstalled)
                            from60To80Active++;
                    }
                    else if (totalMileage < 100000)
                    {
                        from80To100++;

                        if (isCurrentlyInstalled)
                            from80To100Active++;
                    }
                    else
                    {
                        above100++;

                        if (isCurrentlyInstalled)
                            above100Active++;
                    }
                }

                int activeTotal =
                    upTo60Active +
                    from60To80Active +
                    from80To100Active +
                    above100Active +
                    withoutMileageActive;

                var sb = new StringBuilder();
                sb.AppendLine("Аналітика шин:");
                sb.AppendLine();
                sb.AppendLine($"До 60 тис. - {upTo60}");
                sb.AppendLine($"[в експлуатації {upTo60Active}]");
                sb.AppendLine();
                sb.AppendLine($"60–80 тис. - {from60To80}");
                sb.AppendLine($"[в експлуатації {from60To80Active}]");
                sb.AppendLine();
                sb.AppendLine($"80–100 тис. - {from80To100}");
                sb.AppendLine($"[в експлуатації {from80To100Active}]");
                sb.AppendLine();
                sb.AppendLine($"Понад 100 тис. - {above100}");
                sb.AppendLine($"[в експлуатації {above100Active}]");
                sb.AppendLine();
                sb.AppendLine($"Без визначеного пробігу - {withoutMileage}");
                sb.AppendLine($"[в експлуатації {withoutMileageActive}]");
                sb.AppendLine();
                sb.AppendLine($"Всього: {tyres.Count}");
                sb.AppendLine($"[в експлуатації {activeTotal}]");
                sb.AppendLine();
                sb.AppendLine($"Утильні - {scrapCount}");

                MessageBox.Show(
                    sb.ToString(),
                    "Аналітика шин",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Помилка під час формування аналітики:\n{ex.Message}",
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }

        }
        private static double? GetTyreCurrentTotalMileage(List<TyreOperation> operations)
        {
            if (operations == null || operations.Count == 0)
                return null;

            var ordered = operations
                .OrderBy(o => o.rowNo)
                .ToList();

            var last = ordered.Last();

            bool isTechnicalRow =
                string.IsNullOrWhiteSpace(last.trolleybusInventoryNumber) &&
                string.IsNullOrWhiteSpace(last.installPosition) &&
                last.installDate == null &&
                last.removeDate == null &&
                last.mileagePeriod == null &&
                last.mileageTotal != null;

            if (isTechnicalRow)
                return last.mileageTotal;

            return (last.mileageTotal ?? 0) + (last.mileagePeriod ?? 0);
        }
        private static bool IsTyreCurrentlyInstalled(List<TyreOperation> operations)
        {
            if (operations == null || operations.Count == 0)
                return false;

            var lastInstallOperation = operations
                .Where(o =>
                    !string.IsNullOrWhiteSpace(o.trolleybusInventoryNumber) &&
                    !string.IsNullOrWhiteSpace(o.installPosition) &&
                    o.installDate != null)
                .OrderByDescending(o => o.rowNo)
                .FirstOrDefault();

            if (lastInstallOperation == null)
                return false;

            return lastInstallOperation.removeDate == null;
        }
        private async Task PrefillNewTyreFormFromLastTyreAsync()
        {
            var lastTyre = await _dbContext.GetLastCreatedTyreAsync();

            if (lastTyre == null)
            {
                NewTyreConditionTextBox.Text = string.Empty;
                NewTyreSizeTextBox.Text = string.Empty;
                NewTyreModelTextBox.Text = string.Empty;
                NewTyreSortTextBox.Text = string.Empty;
                NewTyreSerialNumberTextBox.Text = string.Empty;
                return;
            }

            NewTyreConditionTextBox.Text =
                string.Equals(lastTyre.condition?.Trim(), "утильна", StringComparison.OrdinalIgnoreCase)
                    ? "б/в"
                    : (lastTyre.condition ?? string.Empty);

            NewTyreSizeTextBox.Text = lastTyre.size ?? string.Empty;
            NewTyreModelTextBox.Text = lastTyre.model ?? string.Empty;
            NewTyreSortTextBox.Text = lastTyre.sort ?? string.Empty;
            NewTyreSerialNumberTextBox.Text = lastTyre.serialNumber ?? string.Empty;
        }
        private async Task PrepareNewTyreFormAsync()
        {
            NewTyreNumberTextBox.Text = string.Empty;
            await PrefillNewTyreFormFromLastTyreAsync();
            NewTyreNumberTextBox.Focus();
        }
        private static bool IsTyreScrap(Tyre tyre)
        {
            return tyre != null &&
                   string.Equals(tyre.condition?.Trim(), "утильна", StringComparison.OrdinalIgnoreCase);
        }
        private async void MarkTyreAsScrapButton_Click(object sender, RoutedEventArgs e)
        {
            if (_viewModel.SelectedTyre == null)
            {
                MessageBox.Show(
                    "Шину не вибрано.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            var result = MessageBox.Show(
                $"Позначити шину {_viewModel.SelectedTyre.number} як утильну?",
                "Підтвердження",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (result != MessageBoxResult.Yes)
                return;

            _viewModel.SelectedTyre.condition = "утильна";
            _viewModel.SelectedTyre.updatedAt = DateTime.Now;

            await _dbContext.UpdateTyreAsync(_viewModel.SelectedTyre);
            await _viewModel.SearchTyreAsync();

            MessageBox.Show(
                "Шину позначено як утильну.",
                "Успіх",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        private void SetTyreExportBusyState(bool isBusy, string? statusText = null)
        {
            TyreExportProgressPanel.Visibility = isBusy ? Visibility.Visible : Visibility.Collapsed;

            if (!string.IsNullOrWhiteSpace(statusText))
                TyreExportStatusTextBlock.Text = statusText;

            ExportTyresToWordButton.IsEnabled = !isBusy;
            ExportAllTyresToWordButton.IsEnabled = !isBusy;
            ClearTyreExportNumbersButton.IsEnabled = !isBusy;
            TyreExportNumbersTextBox.IsEnabled = !isBusy;
        }
        private async Task LoadTyreFilterDataAsync()
        {
            if (_tyreFilterLoading)
                return;

            _tyreFilterLoading = true;

            try
            {
                var tyres = await _dbContext.Tyres
                    .Find(_ => true)
                    .ToListAsync();

                var operations = await _dbContext.TyreOperations
                    .Find(_ => true)
                    .ToListAsync();

                var operationsByTyre = operations
                    .Where(o => !string.IsNullOrWhiteSpace(o.tyreId))
                    .GroupBy(o => o.tyreId)
                    .ToDictionary(
                        g => g.Key,
                        g => g.OrderBy(o => o.rowNo).ToList());

                var results = new List<TyreFilterResult>();

                foreach (var tyre in tyres)
                {
                    List<TyreOperation> tyreOperations;

                    if (!operationsByTyre.TryGetValue(
                            tyre.id, out tyreOperations))
                    {
                        tyreOperations = new List<TyreOperation>();
                    }
                    var installations = tyreOperations
                        .Where(o =>
                            o.installDate.HasValue &&
                            !string.IsNullOrWhiteSpace(
                                o.trolleybusInventoryNumber) &&
                            !string.IsNullOrWhiteSpace(
                                o.installPosition))
                        .OrderBy(o => o.rowNo)
                        .ToList();

                    var firstInstallation = installations.FirstOrDefault();
                    var lastInstallation = installations.LastOrDefault();
                    bool isScrap = IsTyreScrap(tyre);
                    bool isInstalled =
                        IsTyreCurrentlyInstalled(tyreOperations);

                    string installStatus;

                    if (lastInstallation == null)
                    {
                        installStatus = "Не встановлювалась";
                    }
                    else if (isInstalled)
                    {
                        installStatus = "Встановлена";
                    }
                    else
                    {
                        installStatus = "Знята";
                    }

                    results.Add(new TyreFilterResult
                    {
                        TyreId = tyre.id,

                        Number = tyre.number ?? "",
                        SerialNumber = tyre.serialNumber ?? "",
                        Model = tyre.model ?? "",
                        Size = tyre.size ?? "",
                        Sort = tyre.sort ?? "",
                        Condition = tyre.condition ?? "",

                        FirstInstallDate = firstInstallation?.installDate,

                        IsScrap = isScrap,
                        IsInstalled = isInstalled,
                        HasInstallHistory = lastInstallation != null,

                        InstallStatus = installStatus,

                        LastTrolleybus =
                            lastInstallation?.trolleybusInventoryNumber ?? "",

                        LastPosition =
                            lastInstallation?.installPosition ?? ""
                    });
                }
                _allTyreFilterData = results
                    .OrderBy(t => t.Number, StringComparer.CurrentCultureIgnoreCase)
                    .ToList();

                FillTyreFilterComboBoxes();

                _tyreFilterLoaded = true;

                ApplyTyreFilters();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Помилка завантаження шин:\n{ex.Message}",
                    "Помилка",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                _tyreFilterLoading = false;
            }
        }
        private void FillTyreFilterComboBoxes()
        {
            string previousYear =
                TyreFilterYearComboBox.SelectedItem?.ToString() ?? "Усі";

            int previousMonth = 0;

            if (TyreFilterMonthComboBox.SelectedItem is ComboBoxItem oldMonthItem)
                previousMonth = Convert.ToInt32(oldMonthItem.Tag);

            string previousCondition =
                TyreFilterScrapComboBox.SelectedItem?.ToString() ?? "Усі";

            string previousSerial =
                GetTyreFilterSelectedValue(TyreFilterSerialComboBox);

            string previousModel =
                GetTyreFilterSelectedValue(TyreFilterModelComboBox);

            string previousSize =
                GetTyreFilterSelectedValue(TyreFilterSizeComboBox);

            string previousSort =
                GetTyreFilterSelectedValue(TyreFilterSortComboBox);

            TyreFilterYearComboBox.Items.Clear();
            TyreFilterYearComboBox.Items.Add("Усі");

            foreach (int year in _allTyreFilterData
                .Where(t => t.FirstInstallDate.HasValue)
                .Select(t => t.FirstInstallDate.Value.Year)
                .Distinct()
                .OrderByDescending(y => y))
            {
                TyreFilterYearComboBox.Items.Add(year.ToString());
            }

            TyreFilterYearComboBox.SelectedItem =
                TyreFilterYearComboBox.Items.Contains(previousYear)
                    ? previousYear
                    : "Усі";
            TyreFilterMonthComboBox.Items.Clear();

            TyreFilterMonthComboBox.Items.Add(
                new ComboBoxItem { Content = "Усі", Tag = 0 });

            for (int month = 1; month <= 12; month++)
            {
                TyreFilterMonthComboBox.Items.Add(
                    new ComboBoxItem
                    {
                        Content = TyreFilterCulture.DateTimeFormat.GetMonthName(month),
                        Tag = month
                    });
            }

            TyreFilterMonthComboBox.SelectedItem =
                TyreFilterMonthComboBox.Items
                    .OfType<ComboBoxItem>()
                    .FirstOrDefault(i => Convert.ToInt32(i.Tag) == previousMonth)
                ?? TyreFilterMonthComboBox.Items[0];

            TyreFilterScrapComboBox.Items.Clear();
            TyreFilterScrapComboBox.Items.Add("Усі");

            foreach (string condition in _allTyreFilterData
                .Select(t => t.Condition?.Trim())
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(c => c))
            {
                TyreFilterScrapComboBox.Items.Add(condition);
            }

            TyreFilterScrapComboBox.SelectedItem =
                TyreFilterScrapComboBox.Items
                    .OfType<string>()
                    .FirstOrDefault(c => string.Equals(
                        c, previousCondition, StringComparison.OrdinalIgnoreCase))
                ?? "Усі";

            var textFilters = new[]
            {
                new
                {
                    Combo = TyreFilterSerialComboBox,
                    Values = _allTyreFilterData.Select(t => t.SerialNumber),
                    Previous = previousSerial
                },
                new
                {
                    Combo = TyreFilterModelComboBox,
                    Values = _allTyreFilterData.Select(t => t.Model),
                    Previous = previousModel
                },
                new
                {
                    Combo = TyreFilterSizeComboBox,
                    Values = _allTyreFilterData.Select(t => t.Size),
                    Previous = previousSize
                },
                new
                {
                    Combo = TyreFilterSortComboBox,
                    Values = _allTyreFilterData.Select(t => t.Sort),
                    Previous = previousSort
                }
            };

            foreach (var filter in textFilters)
            {
                filter.Combo.Items.Clear();
                filter.Combo.Items.Add("Усі");

                foreach (string value in filter.Values
                    .Where(v => !string.IsNullOrWhiteSpace(v))
                    .Select(v => v.Trim())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(v => v))
                {
                    filter.Combo.Items.Add(value);
                }

                filter.Combo.SelectedItem =
                    filter.Combo.Items
                        .OfType<string>()
                        .FirstOrDefault(v => string.Equals(
                            v, filter.Previous, StringComparison.OrdinalIgnoreCase))
                    ?? "Усі";
            }
        }
        private static string GetTyreFilterSelectedValue(ComboBox comboBox)
        {
            string value = comboBox.SelectedItem?.ToString()?.Trim() ?? "";

            return value == "Усі" ? "" : value;
        }
        private void ApplyTyreFilters()
        {
            string yearText =
                TyreFilterYearComboBox.SelectedItem?.ToString() ?? "Усі";

            int? year = int.TryParse(yearText, out int parsedYear)
                ? parsedYear
                : null;

            int month = 0;

            if (TyreFilterMonthComboBox.SelectedItem is ComboBoxItem monthItem)
            {
                month = Convert.ToInt32(monthItem.Tag);
            }

            int scrapFilter = TyreFilterScrapComboBox.SelectedIndex;
            int installedFilter = TyreFilterInstalledComboBox.SelectedIndex;

            string serial = GetTyreFilterSelectedValue(TyreFilterSerialComboBox);
            string model = GetTyreFilterSelectedValue(TyreFilterModelComboBox);
            string size = GetTyreFilterSelectedValue(TyreFilterSizeComboBox);
            string sort = GetTyreFilterSelectedValue(TyreFilterSortComboBox);

            IEnumerable<TyreFilterResult> query = _allTyreFilterData;
            if (year.HasValue)
            {
                query = query.Where(t =>
                    t.FirstInstallDate?.Year == year.Value);
            }
            if (month > 0)
            {
                query = query.Where(t =>
                    t.FirstInstallDate?.Month == month);
            }
            string selectedCondition =
                TyreFilterScrapComboBox.SelectedItem?.ToString()?.Trim() ?? "Усі";

            if (!string.Equals(selectedCondition, "Усі",
                    StringComparison.OrdinalIgnoreCase))
            {
                query = query.Where(t =>
                    string.Equals(
                        t.Condition?.Trim(),
                        selectedCondition,
                        StringComparison.OrdinalIgnoreCase));
            }
            switch (installedFilter)
            {
                case 1:
                    query = query.Where(t => t.IsInstalled);
                    break;

                case 2:
                    query = query.Where(t =>
                        t.HasInstallHistory && !t.IsInstalled);
                    break;

                case 3:
                    query = query.Where(t => !t.HasInstallHistory);
                    break;
            }
            if (!string.IsNullOrWhiteSpace(serial))
            {
                query = query.Where(t =>
                    ContainsTyreFilterText(t.SerialNumber, serial));
            }
            if (!string.IsNullOrWhiteSpace(model))
            {
                query = query.Where(t =>
                    ContainsTyreFilterText(t.Model, model));
            }
            if (!string.IsNullOrWhiteSpace(size))
            {
                query = query.Where(t =>
                    ContainsTyreFilterText(t.Size, size));
            }
            if (!string.IsNullOrWhiteSpace(sort))
            {
                query = query.Where(t =>
                    ContainsTyreFilterText(t.Sort, sort));
            }

            _filteredTyreData = query.ToList();

            FilteredTyresDataGrid.ItemsSource = null;
            FilteredTyresDataGrid.ItemsSource = _filteredTyreData;

            TyreFilterCountTextBlock.Text =
                _filteredTyreData.Count.ToString();
        }
        private static bool ContainsTyreFilterText(string source, string filter)
        {
            return (source ?? "").IndexOf(
                filter,
                StringComparison.OrdinalIgnoreCase) >= 0;
        }
        private async void ApplyTyreFiltersButton_Click( object sender, RoutedEventArgs e)
        {
            if (!_tyreFilterLoaded)
            {
                await LoadTyreFilterDataAsync();
                return;
            }

            ApplyTyreFilters();
        }
        private void ResetTyreFiltersButton_Click( object sender, RoutedEventArgs e)
        {
            TyreFilterYearComboBox.SelectedIndex = 0;
            TyreFilterMonthComboBox.SelectedIndex = 0;
            TyreFilterScrapComboBox.SelectedIndex = 0;
            TyreFilterInstalledComboBox.SelectedIndex = 0;

            TyreFilterSerialComboBox.SelectedIndex = 0;
            TyreFilterModelComboBox.SelectedIndex = 0;
            TyreFilterSizeComboBox.SelectedIndex = 0;
            TyreFilterSortComboBox.SelectedIndex = 0;

            if (_tyreFilterLoaded)
            {
                ApplyTyreFilters();
            }
        }
        private async void ReloadTyreFiltersButton_Click( object sender, RoutedEventArgs e)
        {
            await LoadTyreFilterDataAsync();
        }
        private List<string> GetActiveTyreFilterDescriptions()
        {
            var descriptions = new List<string>();

            string year =
                TyreFilterYearComboBox.SelectedItem?.ToString() ?? "Усі";

            if (year != "Усі")
            {
                descriptions.Add($"Рік першого встановлення: {year}");
            }

            if (TyreFilterMonthComboBox.SelectedIndex > 0)
            {
                string month =
                    (TyreFilterMonthComboBox.SelectedItem as ComboBoxItem)
                        ?.Content?.ToString() ?? "";

                descriptions.Add(
                    $"Місяць першого встановлення: {month}");
            }

            string selectedCondition =
                TyreFilterScrapComboBox.SelectedItem?.ToString()?.Trim() ?? "Усі";

            if (selectedCondition != "Усі")
            {
                descriptions.Add($"Стан шини: {selectedCondition}");
            }

            if (TyreFilterInstalledComboBox.SelectedIndex > 0)
            {
                string status =
                    (TyreFilterInstalledComboBox.SelectedItem as ComboBoxItem)
                        ?.Content?.ToString() ?? "";

                descriptions.Add($"Встановлення: {status}");
            }

            AddTyreTextFilterDescription(
                descriptions,
                "Серійний номер",
                TyreFilterSerialComboBox.Text);

            AddTyreTextFilterDescription(
                descriptions,
                "Модель",
                TyreFilterModelComboBox.Text);

            AddTyreTextFilterDescription(
                descriptions,
                "Розмір",
                TyreFilterSizeComboBox.Text);

            AddTyreTextFilterDescription(
                descriptions,
                "Сорт",
                TyreFilterSortComboBox.Text);

            return descriptions;
        }
        private static void AddTyreTextFilterDescription( List<string> descriptions, string title, string value)
        {
            if (!string.IsNullOrWhiteSpace(value))
            {
                descriptions.Add($"{title}: {value.Trim()}");
            }
        }
        private string GetTyreFilterDocumentTitle()
        {
            return GetActiveTyreFilterDescriptions().Count == 0
                ? "ПЕРЕЛІК УСІХ ШИН"
                : "ПЕРЕЛІК ШИН ЗА ЗАДАНИМИ КРИТЕРІЯМИ";
        }
        private void ExportFilteredTyresTxtButton_Click( object sender, RoutedEventArgs e)
        {
            if (!ValidateTyreFilterExport())
                return;

            var dialog = new SaveFileDialog
            {
                Title = "Зберегти список шин",
                Filter = "Текстовий файл (*.txt)|*.txt",
                DefaultExt = ".txt",
                AddExtension = true,
                FileName = GetTyreFilterExportFileName() + ".txt"
            };

            if (dialog.ShowDialog() != true)
                return;

            try
            {
                var sb = new StringBuilder();

                var filters = GetActiveTyreFilterDescriptions();

                sb.AppendLine(GetTyreFilterDocumentTitle());
                sb.AppendLine();

                foreach (string filter in filters)
                {
                    sb.AppendLine(filter);
                }

                if (filters.Count > 0)
                {
                    sb.AppendLine();
                }

                sb.AppendLine(
                    $"Кількість шин: {_filteredTyreData.Count}");

                sb.AppendLine(
                    $"Дата формування: {DateTime.Now:dd.MM.yyyy HH:mm}");

                sb.AppendLine();

                int index = 1;

                foreach (var tyre in _filteredTyreData)
                {
                    sb.AppendLine(
                        $"{index}. Шина: {tyre.Number}");

                    sb.AppendLine(
                        $"   Серійний номер: {tyre.SerialNumber}");

                    sb.AppendLine(
                        $"   Модель: {tyre.Model}");

                    sb.AppendLine(
                        $"   Розмір: {tyre.Size}");

                    sb.AppendLine(
                        $"   Сорт: {tyre.Sort}");

                    sb.AppendLine(
                        $"   Стан: {tyre.Condition}");

                    sb.AppendLine(
                        $"   Перше встановлення: " +
                        FormatTyreFilterDate(tyre.FirstInstallDate));

                    sb.AppendLine(
                        $"   Статус: {tyre.InstallStatus}");

                    sb.AppendLine(
                        $"   Тролейбус: {tyre.LastTrolleybus}");

                    sb.AppendLine(
                        $"   Позиція: {tyre.LastPosition}");

                    sb.AppendLine(
                        $"   Дата першого встановлення: " +
                        FormatTyreFilterDate(tyre.FirstInstallDate));

                    sb.AppendLine();

                    index++;
                }

                File.WriteAllText(
                    dialog.FileName,
                    sb.ToString(),
                    new UTF8Encoding(true));

                ShowTyreFilterExportSuccess(dialog.FileName);
            }
            catch (Exception ex)
            {
                ShowTyreFilterExportError(ex);
            }
        }
        private void ExportFilteredTyresWordButton_Click( object sender, RoutedEventArgs e)
        {
            if (!ValidateTyreFilterExport())
                return;

            var dialog = new SaveFileDialog
            {
                Title = "Зберегти список шин у Word",
                Filter = "Документ Word (*.docx)|*.docx",
                DefaultExt = ".docx",
                AddExtension = true,
                FileName = GetTyreFilterExportFileName() + ".docx"
            };

            if (dialog.ShowDialog() != true)
                return;

            try
            {
                BuildFilteredTyresWordDocument(dialog.FileName);

                ShowTyreFilterExportSuccess(dialog.FileName);
            }
            catch (Exception ex)
            {
                ShowTyreFilterExportError(ex);
            }
        }
        private void BuildFilteredTyresWordDocument(string filePath)
        {
            using var document = WordprocessingDocument.Create(
                filePath,
                WordprocessingDocumentType.Document);

            var mainPart = document.AddMainDocumentPart();

            mainPart.Document = new W.Document();

            var body = new W.Body();

            body.Append(CreateTyreFilterParagraph(
                GetTyreFilterDocumentTitle(),
                true,
                "28",
                true));

            foreach (string filter in GetActiveTyreFilterDescriptions())
            {
                body.Append(CreateTyreFilterParagraph(
                    filter,
                    false,
                    "20"));
            }

            body.Append(CreateTyreFilterParagraph(
                $"Кількість шин: {_filteredTyreData.Count}",
                true,
                "22"));

            body.Append(CreateTyreFilterParagraph(
                $"Дата формування: {DateTime.Now:dd.MM.yyyy HH:mm}",
                false,
                "20"));

            body.Append(CreateTyreFilterParagraph(
                "",
                false,
                "20"));

            var table = new W.Table();

            table.AppendChild(new W.TableProperties(
                new W.TableBorders(
                    new W.TopBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 6
                    },
                    new W.BottomBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 6
                    },
                    new W.LeftBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 6
                    },
                    new W.RightBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 6
                    },
                    new W.InsideHorizontalBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 4
                    },
                    new W.InsideVerticalBorder
                    {
                        Val = W.BorderValues.Single,
                        Size = 4
                    }
                ),
                new W.TableWidth
                {
                    Width = "5000",
                    Type = W.TableWidthUnitValues.Pct
                }
            ));

            string[] headers =
            {
                "№",
                "№ шини",
                "Серійний номер",
                "Модель",
                "Розмір",
                "Сорт",
                "Стан",
                "Перше встановлення",
                "Статус",
                "Тролейбус",
                "Позиція",
                "Дата першого встановлення",
            };

            var headerRow = new W.TableRow();

            foreach (string header in headers)
            {
                headerRow.Append(
                    CreateTyreFilterWordCell(header, true));
            }

            table.Append(headerRow);

            int rowNumber = 1;

            foreach (var tyre in _filteredTyreData)
            {
                var row = new W.TableRow();

                string[] values =
                {
                    rowNumber.ToString(),
                    tyre.Number,
                    tyre.SerialNumber,
                    tyre.Model,
                    tyre.Size,
                    tyre.Sort,
                    tyre.Condition,
                    FormatTyreFilterDate(tyre.FirstInstallDate),
                    tyre.InstallStatus,
                    tyre.LastTrolleybus,
                    tyre.LastPosition,
                    FormatTyreFilterDate(tyre.FirstInstallDate),
                };

                foreach (string value in values)
                {
                    row.Append(
                        CreateTyreFilterWordCell(value, false));
                }

                table.Append(row);

                rowNumber++;
            }

            body.Append(table);

            body.Append(new W.SectionProperties(
                new W.PageSize
                {
                    Width = 16838,
                    Height = 11906,
                    Orient = W.PageOrientationValues.Landscape
                },
                new W.PageMargin
                {
                    Top = 720,
                    Right = 500,
                    Bottom = 720,
                    Left = 500,
                    Header = 360,
                    Footer = 360,
                    Gutter = 0
                }
            ));

            mainPart.Document.Append(body);
            mainPart.Document.Save();
        }
        private static W.Paragraph CreateTyreFilterParagraph( string text, bool bold, string fontSize, bool centered = false)
        {
            var runProperties = new W.RunProperties(
                new W.RunFonts
                {
                    Ascii = "Times New Roman",
                    HighAnsi = "Times New Roman"
                },
                new W.FontSize
                {
                    Val = fontSize
                });

            if (bold)
            {
                runProperties.Append(new W.Bold());
            }

            var run = new W.Run();

            run.Append(runProperties);

            run.Append(new W.Text(text ?? "")
            {
                Space = SpaceProcessingModeValues.Preserve
            });

            var paragraph = new W.Paragraph();

            paragraph.Append(new W.ParagraphProperties(
                new W.Justification
                {
                    Val = centered
                        ? W.JustificationValues.Center
                        : W.JustificationValues.Left
                },
                new W.SpacingBetweenLines
                {
                    After = "100"
                }
            ));

            paragraph.Append(run);

            return paragraph;
        }
        private static W.TableCell CreateTyreFilterWordCell( string text, bool isHeader)
        {
            var cell = new W.TableCell();

            var properties = new W.TableCellProperties(
                new W.TableCellVerticalAlignment
                {
                    Val = W.TableVerticalAlignmentValues.Center
                });

            if (isHeader)
            {
                properties.Append(new W.Shading
                {
                    Fill = "E7E7E7",
                    Val = W.ShadingPatternValues.Clear
                });
            }

            cell.Append(properties);

            cell.Append(CreateTyreFilterParagraph(
                text ?? "",
                isHeader,
                "16",
                isHeader));

            return cell;
        }
        private bool ValidateTyreFilterExport()
        {
            if (!_tyreFilterLoaded)
            {
                MessageBox.Show(
                    "Спочатку завантажте дані шин.",
                    "Увага",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return false;
            }

            ApplyTyreFilters();

            if (_filteredTyreData.Count == 0)
            {
                MessageBox.Show(
                    "За вибраними фільтрами шин не знайдено.",
                    "Немає результатів",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);

                return false;
            }

            return true;
        }
        private static string FormatTyreFilterDate(DateTime? date)
        {
            return date?.ToString("dd.MM.yyyy") ?? "—";
        }
        private string GetTyreFilterExportFileName()
        {
            string year =
                TyreFilterYearComboBox.SelectedItem?.ToString() ?? "Усі";

            string suffix = year != "Усі"
                ? $"_{year}"
                : "";

            return $"Перелік_шин{suffix}_{DateTime.Now:yyyyMMdd_HHmmss}";
        }
        private static void ShowTyreFilterExportSuccess(string filePath)
        {
            MessageBox.Show(
                $"Список шин збережено.\n\n{filePath}",
                "Експорт завершено",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        private static void ShowTyreFilterExportError(Exception ex)
        {
            MessageBox.Show(
                $"Не вдалося зберегти список шин:\n{ex.Message}",
                "Помилка експорту",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
    }

}
//private async void ImportTyresFromExcelButton_Click(object sender, RoutedEventArgs e)
//{
//    var openFileDialog = new OpenFileDialog
//    {
//        Title = "Виберіть Excel-файл із шинами",
//        Filter = "Excel files (*.xlsx)|*.xlsx|Excel files (*.xls)|*.xls"
//    };

//    if (openFileDialog.ShowDialog() != true)
//        return;

//    try
//    {
//        int addedTyres = 0;
//        int skippedTyres = 0;
//        int addedOperations = 0;
//        int skippedOperations = 0;

//        using var workbook = new XLWorkbook(openFileDialog.FileName);

//        var tyresSheet = workbook.Worksheet(1);
//        var operationsSheet = workbook.Worksheet(2);

//        var tyreMap = new Dictionary<string, Tyre>();

//        int tyresLastRow = tyresSheet.LastRowUsed()?.RowNumber() ?? 0;

//        for (int row = 2; row <= tyresLastRow; row++)
//        {
//            string tyreNumber = GetCellString(tyresSheet.Cell(row, 1));
//            if (string.IsNullOrWhiteSpace(tyreNumber))
//                continue;

//            var existingTyre = await _dbContext.GetTyreByNumberAsync(tyreNumber);
//            if (existingTyre != null)
//            {
//                tyreMap[tyreNumber] = existingTyre;
//                skippedTyres++;
//                continue;
//            }

//            var tyre = new Tyre
//            {
//                number = tyreNumber,
//                condition = GetCellString(tyresSheet.Cell(row, 2)),
//                size = GetCellString(tyresSheet.Cell(row, 3)),
//                model = GetCellString(tyresSheet.Cell(row, 4)),
//                sort = GetCellString(tyresSheet.Cell(row, 5)),
//                serialNumber = GetCellString(tyresSheet.Cell(row, 6))
//            };

//            await _dbContext.AddTyreAsync(tyre);

//            var insertedTyre = await _dbContext.GetTyreByNumberAsync(tyreNumber);
//            if (insertedTyre != null)
//            {
//                tyreMap[tyreNumber] = insertedTyre;
//                addedTyres++;
//            }
//        }

//        int operationsLastRow = operationsSheet.LastRowUsed()?.RowNumber() ?? 0;

//        for (int row = 2; row <= operationsLastRow; row++)
//        {
//            string tyreNumber = GetCellString(operationsSheet.Cell(row, 1));
//            if (string.IsNullOrWhiteSpace(tyreNumber))
//                continue;

//            if (!tyreMap.TryGetValue(tyreNumber, out Tyre tyre))
//            {
//                tyre = await _dbContext.GetTyreByNumberAsync(tyreNumber);
//                if (tyre == null)
//                {
//                    skippedOperations++;
//                    continue;
//                }

//                tyreMap[tyreNumber] = tyre;
//            }

//            int rowNo = 0;
//            int.TryParse(GetCellString(operationsSheet.Cell(row, 2)), out rowNo);
//            if (rowNo <= 0)
//            {
//                skippedOperations++;
//                continue;
//            }

//            bool operationExists = await _dbContext.TyreOperationExistsAsync(tyre.id, rowNo);
//            if (operationExists)
//            {
//                skippedOperations++;
//                continue;
//            }

//            string mileageTotalText = GetCellString(operationsSheet.Cell(row, 8));
//            double? mileageTotal = null;

//            if (!string.Equals(mileageTotalText, "початок", StringComparison.OrdinalIgnoreCase))
//            {
//                mileageTotal = ParseExcelDouble(mileageTotalText);
//            }

//            var operation = new TyreOperation
//            {
//                tyreId = tyre.id,
//                rowNo = rowNo,
//                trolleybusInventoryNumber = GetCellString(operationsSheet.Cell(row, 3)),
//                installPosition = GetCellString(operationsSheet.Cell(row, 4)),
//                installDate = ParseExcelDate(GetCellString(operationsSheet.Cell(row, 5))),
//                removeDate = ParseExcelDate(GetCellString(operationsSheet.Cell(row, 6))),
//                mileagePeriod = ParseExcelDouble(GetCellString(operationsSheet.Cell(row, 7))),
//                mileageTotal = mileageTotal,
//                replacementReason = GetCellString(operationsSheet.Cell(row, 9))
//            };

//            await _dbContext.AddTyreOperationAsync(operation);
//            addedOperations++;
//        }

//        MessageBox.Show(
//            $"Імпорт завершено.\n\n" +
//            $"Додано шин: {addedTyres}\n" +
//            $"Пропущено шин: {skippedTyres}\n" +
//            $"Додано операцій: {addedOperations}\n" +
//            $"Пропущено операцій: {skippedOperations}",
//            "Імпорт Excel",
//            MessageBoxButton.OK,
//            MessageBoxImage.Information);
//    }
//    catch (Exception ex)
//    {
//        MessageBox.Show(
//            $"Помилка під час імпорту Excel:\n{ex.Message}",
//            "Помилка",
//            MessageBoxButton.OK,
//            MessageBoxImage.Error);
//    }
//}

//private static DateTime? ParseExcelDate(string value)
//{
//    if (string.IsNullOrWhiteSpace(value))
//        return null;

//    DateTime parsedDate;

//    if (DateTime.TryParse(value, out parsedDate))
//    {
//        return parsedDate.Date.ToLocalTime();
//    }

//    if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out double oaDate))
//    {
//        try
//        {
//            parsedDate = DateTime.FromOADate(oaDate);
//            return parsedDate.Date.ToLocalTime();
//        }
//        catch
//        {
//            return null;
//        }
//    }

//    return null;
//}
//private static double? ParseExcelDouble(string value)
//{
//    if (string.IsNullOrWhiteSpace(value))
//        return null;

//    value = value.Trim();

//    if (string.Equals(value, "початок", StringComparison.OrdinalIgnoreCase))
//        return null;

//    value = value.Replace(" ", "");

//    if (double.TryParse(value, NumberStyles.Any, new CultureInfo("uk-UA"), out double parsedUa))
//        return parsedUa;

//    if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsedInvariant))
//        return parsedInvariant;

//    var normalized = value.Replace(',', '.');
//    if (double.TryParse(normalized, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsedNormalized))
//        return parsedNormalized;

//    return null;
//}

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


