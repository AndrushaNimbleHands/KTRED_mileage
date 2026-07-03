using MongoDB.Driver;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class MainViewModel : INotifyPropertyChanged
    {
        private readonly MongoDbContext _dbContext;

        private ObservableCollection<Trolleybus> _trolleybuses;
        public ObservableCollection<int> TrolleybusNumbers { get; set; }
        private ObservableCollection<TrolleybusData> _trolleybusCollection;
        private ObservableCollection<TrolleybusType> _trolleybusTypes;
        private ObservableCollection<string> _trolleybusTypeNames;
        private TrolleybusType? _selectedTrolleybusType;
        public bool IsTo2Calculated { get; set; }

        private string _searchText;
        private int? _selectedTrolleybus;
        private bool _isSelectingItem = false;

        private string _tyreSearchText;
        private Tyre? _selectedTyre;
        private TyreOperation? _lastTyreOperation;
        private TyreOperation _currentTyreOperation;
        private ObservableCollection<TyreOperation> _tyreOperations;
        private bool _hasPendingTechnicalOperation;
        private string _tyreExportNumbersText;
        private Dictionary<string, string> _installedTyresByTrolleybus = new();
        public bool IsTyresCacheLoaded { get; private set; }
        public string TyreExportNumbersText
        {
            get => _tyreExportNumbersText;
            set
            {
                _tyreExportNumbersText = value;
                OnPropertyChanged();
            }
        }
        public bool HasPendingTechnicalOperation
        {
            get => _hasPendingTechnicalOperation;
            set
            {
                _hasPendingTechnicalOperation = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CanEditRemoveDate));
            }
        }

        public bool CanEditRemoveDate => !HasPendingTechnicalOperation;
        public DateTime? LastTyreOperationRemoveDateDisplay
        {
            get
            {
                if (LastTyreOperation == null)
                    return null;

                if (!IsSummaryRow(LastTyreOperation))
                    return LastTyreOperation.removeDate;

                var previousRealOperation = TyreOperations
                    .Where(o => !IsSummaryRow(o) && o.rowNo < LastTyreOperation.rowNo)
                    .OrderByDescending(o => o.rowNo)
                    .FirstOrDefault();

                return previousRealOperation?.removeDate;
            }
        }
        public bool IsSummaryRowPublic(TyreOperation operation) => IsSummaryRow(operation);
        public string NormalizeTyreNumberPublic(String text) => NormalizeTyreNumber(text);

        public TrolleybusType? SelectedTrolleybusType
        {
            get => _selectedTrolleybusType;
            set
            {
                _selectedTrolleybusType = value;
                OnPropertyChanged(nameof(SelectedTrolleybusType));
            }
        }

        public ObservableCollection<TrolleybusType> TrolleybusTypes
        {
            get => _trolleybusTypes;
            set { _trolleybusTypes = value; OnPropertyChanged(); }
        }

        public ObservableCollection<string> TrolleybusTypeNames
        {
            get => _trolleybusTypeNames;
            set { _trolleybusTypeNames = value; OnPropertyChanged(); }
        }

        public ObservableCollection<Trolleybus> Trolleybuses
        {
            get => _trolleybuses;
            set { _trolleybuses = value; OnPropertyChanged(); }
        }

        public ObservableCollection<TrolleybusData> TrolleybusCollection
        {
            get => _trolleybusCollection;
            set { _trolleybusCollection = value; OnPropertyChanged(); }
        }

        public string TyreSearchText
        {
            get => _tyreSearchText;
            set
            {
                _tyreSearchText = value;
                OnPropertyChanged();
            }
        }

        public Tyre? SelectedTyre
        {
            get => _selectedTyre;
            set
            {
                _selectedTyre = value;
                OnPropertyChanged();
            }
        }

        public TyreOperation? LastTyreOperation
        {
            get => _lastTyreOperation;
            set
            {
                _lastTyreOperation = value;
                OnPropertyChanged();
            }
        }

        public TyreOperation CurrentTyreOperation
        {
            get => _currentTyreOperation;
            set
            {
                _currentTyreOperation = value;
                OnPropertyChanged();
            }
        }

        public ObservableCollection<TyreOperation> TyreOperations
        {
            get => _tyreOperations;
            set
            {
                _tyreOperations = value;
                OnPropertyChanged();
            }
        }


        public MainViewModel()
        {
            _dbContext = new MongoDbContext();

            Trolleybuses = new ObservableCollection<Trolleybus>();
            TrolleybusNumbers = new ObservableCollection<int>();
            TrolleybusCollection = new ObservableCollection<TrolleybusData>();
            TrolleybusTypes = new ObservableCollection<TrolleybusType>();
            TrolleybusTypeNames = new ObservableCollection<string>();

            TyreOperations = new ObservableCollection<TyreOperation>();
            CurrentTyreOperation = new TyreOperation();
            _ = InitializeAsync();

            _ = LoadTrolleybusesNumbersAsync();
            _ = LoadTrolleybusesAsync();
            _ = LoadTrolleybusTypesAsync();
            _ = LoadTrolleybusTypeNamesAsync();
            _ = LoadInstalledTyresCacheAsync();
        }

        private async Task InitializeAsync()
        {
            await _dbContext.CreateCollectionIfNotExists("TrolleybusTypes");
            await _dbContext.CreateCollectionIfNotExists("Tyres");
            await _dbContext.CreateCollectionIfNotExists("TyreOperations");
        }

        public string SearchText
        {
            get => _searchText;
            set
            {
                _searchText = value;
                OnPropertyChanged(nameof(SearchText));

                if (!_isSelectingItem)
                {
                    FilterTrolleybusNumbers();
                }
            }
        }

        public int? SelectedTrolleybus
        {
            get => _selectedTrolleybus;
            set
            {
                _isSelectingItem = true;
                _selectedTrolleybus = value;
                if (_selectedTrolleybus.HasValue)
                {
                    SearchText = _selectedTrolleybus.ToString();
                }
                _isSelectingItem = false;
                OnPropertyChanged(nameof(SelectedTrolleybus));
            }
        }

        public async Task LoadTrolleybusTypesAsync()
        {
            var typesList = await _dbContext.TrolleybusTypes.Find(_ => true).ToListAsync();
            TrolleybusTypes.Clear();
            foreach (var type in typesList)
            {
                TrolleybusTypes.Add(type);
            }
        }
        public async Task LoadTrolleybusTypeNamesAsync()
        {
            var typesList = await _dbContext.TrolleybusTypes.Find(_ => true).ToListAsync();
            TrolleybusTypeNames.Clear();
            foreach (var type in typesList)
            {
                TrolleybusTypeNames.Add(type.typeName);
            }
        }
        public async Task LoadTrolleybusesNumbersAsync()
        {
            var numbers = await _dbContext.GetTrolleybusNumbersAsync();
            numbers.Sort();

            TrolleybusNumbers.Clear();
            foreach (var number in numbers)
            {
                TrolleybusNumbers.Add(number);
            }
        }
        public async Task LoadTrolleybusesAsync()
        {
            var trolleybuses = await _dbContext.Trolleybuses.Find(_ => true).ToListAsync();
            trolleybuses = trolleybuses.OrderBy(t => t.tailNumber).ToList();

            Trolleybuses.Clear();
            foreach (var trolleybus in trolleybuses)
            {
                Trolleybuses.Add(trolleybus);
            }
        }
        private async void FilterTrolleybusNumbers()
        {
            var allNumbers = await _dbContext.GetTrolleybusNumbersAsync();

            if (string.IsNullOrWhiteSpace(SearchText))
            {
                TrolleybusNumbers.Clear();
                foreach (var number in allNumbers)
                {
                    TrolleybusNumbers.Add(number);
                }
                return;
            }

            var filtered = allNumbers
                .Where(n => n.ToString().Contains(SearchText.Trim()))
                .ToList();

            TrolleybusNumbers.Clear();
            foreach (var number in filtered)
            {
                TrolleybusNumbers.Add(number);
            }
        }
        public async Task<bool> IsTrolleybusTypeExists(string typeName)
        {
            var existingType = await _dbContext.TrolleybusTypes
                .Find(t => t.typeName == typeName)
                .FirstOrDefaultAsync();

            return existingType != null;
        }
        public async Task<bool> IsTrolleybusTailNumberExistsAsync(string trolleybusNumber)
        {
            if (string.IsNullOrWhiteSpace(trolleybusNumber))
                return false;

            trolleybusNumber = trolleybusNumber.Trim();

            var existing = await _dbContext.Trolleybuses
                .Find(tb => tb.tailNumber.ToString() == trolleybusNumber)
                .FirstOrDefaultAsync();

            return existing != null;
        }
        public async Task SearchTyreAsync()
        {
            TyreOperations.Clear();
            LastTyreOperation = null;
            SelectedTyre = null;
            CurrentTyreOperation = new TyreOperation();
            OnPropertyChanged(nameof(CurrentTyreOperation));

            if (string.IsNullOrWhiteSpace(TyreSearchText))
                return;

            var normalizedSearch = NormalizeTyreNumber(TyreSearchText);
            SelectedTyre = await _dbContext.GetTyreByNumberAsync(normalizedSearch);

            if (SelectedTyre == null)
                return;

            var operations = await _dbContext.GetTyreOperationsAsync(SelectedTyre.id);

            foreach (var operation in operations.OrderBy(o => o.rowNo))
            {
                TyreOperations.Add(operation);
            }

            LastTyreOperation = TyreOperations.LastOrDefault();
            RecalculateAllTyreOperationsTotals();
            FillCurrentTyreOperationFromLast();
            OnPropertyChanged(nameof(LastTyreOperationRemoveDateDisplay));
        }
        public async Task SaveCurrentTyreOperationAsync()
        {
            if (SelectedTyre == null)
                return;

            var lastTechnicalOperation = GetLastTechnicalOperation();
            var lastRealOperation = GetLastRealTyreOperation();

            if (lastTechnicalOperation == null && lastRealOperation == null)
            {
                var firstOperation = new TyreOperation
                {
                    tyreId = SelectedTyre.id,
                    rowNo = 1,
                    trolleybusInventoryNumber = CurrentTyreOperation.trolleybusInventoryNumber,
                    installPosition = CurrentTyreOperation.installPosition,
                    installDate = CurrentTyreOperation.installDate?.ToLocalTime(),
                    removeDate = null,
                    mileagePeriod = null,
                    mileageTotal = null, 
                    replacementReason = CurrentTyreOperation.replacementReason?.Trim() ?? ""
                };

                await _dbContext.AddTyreOperationAsync(firstOperation);
                await SearchTyreAsync();
                return;
            }

            if (lastTechnicalOperation != null)
            {
                lastTechnicalOperation.trolleybusInventoryNumber = CurrentTyreOperation.trolleybusInventoryNumber;
                lastTechnicalOperation.installPosition = CurrentTyreOperation.installPosition;
                lastTechnicalOperation.installDate = CurrentTyreOperation.installDate?.ToLocalTime();
                lastTechnicalOperation.replacementReason = CurrentTyreOperation.replacementReason?.Trim();
                lastTechnicalOperation.updatedAt = DateTime.Now;

                await _dbContext.UpdateTyreOperationAsync(lastTechnicalOperation);
                await SearchTyreAsync();
                return;
            }

            var previousRemoveDate = CurrentTyreOperation.removeDate?.ToLocalTime();
            var closingMileagePeriod = CurrentTyreOperation.mileagePeriod;
            var reason = CurrentTyreOperation.replacementReason?.Trim();

            lastRealOperation.removeDate = previousRemoveDate;
            lastRealOperation.mileagePeriod = closingMileagePeriod;
            lastRealOperation.updatedAt = DateTime.Now;

            await _dbContext.UpdateTyreOperationAsync(lastRealOperation);

            double newMileageTotalStart =
                (lastRealOperation.mileageTotal ?? 0) +
                (lastRealOperation.mileagePeriod ?? 0);

            var nextRowNo = TyreOperations.Max(o => (int?)o.rowNo) ?? 0;

            bool createFullNewOperation =
                !string.IsNullOrWhiteSpace(CurrentTyreOperation.trolleybusInventoryNumber) &&
                !string.IsNullOrWhiteSpace(CurrentTyreOperation.installPosition) &&
                CurrentTyreOperation.installDate != null;

            TyreOperation newOperation;

            if (createFullNewOperation)
            {
                newOperation = new TyreOperation
                {
                    tyreId = SelectedTyre.id,
                    rowNo = nextRowNo + 1,
                    trolleybusInventoryNumber = CurrentTyreOperation.trolleybusInventoryNumber,
                    installPosition = CurrentTyreOperation.installPosition,
                    installDate = CurrentTyreOperation.installDate?.ToLocalTime(),
                    removeDate = null,
                    mileagePeriod = null,
                    mileageTotal = newMileageTotalStart,
                    replacementReason = reason
                };
            }
            else
            {
                newOperation = new TyreOperation
                {
                    tyreId = SelectedTyre.id,
                    rowNo = nextRowNo + 1,
                    trolleybusInventoryNumber = "",
                    installPosition = "",
                    installDate = null,
                    removeDate = null,
                    mileagePeriod = null,
                    mileageTotal = newMileageTotalStart,
                    replacementReason = reason
                };
            }

            await _dbContext.AddTyreOperationAsync(newOperation);
            await SearchTyreAsync();
        }
        public async Task SaveEditedTyreDataAsync()
        {
            if (SelectedTyre == null)
                return;
            RecalculateAllTyreOperationsTotals();

            await _dbContext.UpdateTyreAsync(SelectedTyre);

            foreach (var operation in TyreOperations.OrderBy(o => o.rowNo))
            {
                await _dbContext.UpdateTyreOperationAsync(operation);
            }

            await SearchTyreAsync();
        }
        public async Task SaveEditedTyreOperationsAsync()
        {
            if (SelectedTyre == null || TyreOperations.Count == 0)
                return;

            RecalculateAllTyreOperationsTotals();

            foreach (var operation in TyreOperations.OrderBy(o => o.rowNo))
            {
                operation.tyreId = SelectedTyre.id;

                if (string.IsNullOrWhiteSpace(operation.id))
                {
                    await _dbContext.AddTyreOperationAsync(operation);
                }
                else
                {
                    await _dbContext.UpdateTyreOperationAsync(operation);
                }
            }

            await SearchTyreAsync();
        }
        private void FillCurrentTyreOperationFromLast()
        {
            CurrentTyreOperation = new TyreOperation();
            HasPendingTechnicalOperation = false;

            if (SelectedTyre == null)
            {
                OnPropertyChanged(nameof(CurrentTyreOperation));
                OnPropertyChanged(nameof(CurrentTyreMileagePeriodText));
                OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
                return;
            }

            var lastRealOperation = GetLastRealTyreOperation();
            var lastTechnicalOperation = GetLastTechnicalOperation();

            if (lastTechnicalOperation != null)
            {
                HasPendingTechnicalOperation = true;
                CurrentTyreOperation.mileageTotal = lastTechnicalOperation.mileageTotal;
                CurrentTyreOperation.replacementReason = lastTechnicalOperation.replacementReason;

                if (lastRealOperation?.removeDate != null)
                {
                    CurrentTyreOperation.removeDate = lastRealOperation.removeDate;
                }
            }
            else if (lastRealOperation != null)
            {
                CurrentTyreOperation.trolleybusInventoryNumber = lastRealOperation.trolleybusInventoryNumber;
                CurrentTyreOperation.installPosition = lastRealOperation.installPosition;
            }

            OnPropertyChanged(nameof(CurrentTyreOperation));
            RecalculateCurrentTyreMileageTotal();
            OnPropertyChanged(nameof(CurrentTyreMileagePeriodText));
            OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
        }
        public void RecalculateCurrentTyreMileageTotal()
        {
            var realOperations = TyreOperations?
                .Where(o => !IsSummaryRow(o))
                .ToList() ?? new List<TyreOperation>();

            if (realOperations.Count == 0)
            {
                CurrentTyreOperation.mileageTotal = null;
                OnPropertyChanged(nameof(CurrentTyreOperation));
                OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
                return;
            }

            double totalBeforeCurrent = 0;

            var lastReal = realOperations.Last();
            totalBeforeCurrent = (lastReal.mileageTotal ?? 0) + (lastReal.mileagePeriod ?? 0);

            double currentPeriod = CurrentTyreOperation.mileagePeriod ?? 0;
            CurrentTyreOperation.mileageTotal = totalBeforeCurrent + currentPeriod;

            OnPropertyChanged(nameof(CurrentTyreOperation));
            OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
        }
        public void RecalculateAllTyreOperationsTotals()
        {
            var orderedOperations = TyreOperations
                .OrderBy(o => o.rowNo)
                .ToList();

            if (orderedOperations.Count == 0)
            {
                LastTyreOperation = null;
                OnPropertyChanged(nameof(CurrentTyreOperation));
                return;
            }

            var realOperations = orderedOperations
                .Where(o => !IsSummaryRow(o))
                .OrderBy(o => o.rowNo)
                .ToList();

            if (realOperations.Count == 0)
            {
                LastTyreOperation = orderedOperations.LastOrDefault();
                OnPropertyChanged(nameof(TyreOperations));
                OnPropertyChanged(nameof(LastTyreOperation));
                return;
            }

            realOperations[0].mileageTotal = null;

            double runningTotal = realOperations[0].mileagePeriod ?? 0;

            for (int i = 1; i < realOperations.Count; i++)
            {
                realOperations[i].mileageTotal = runningTotal;
                runningTotal += realOperations[i].mileagePeriod ?? 0;
            }

            var summaryRow = orderedOperations.LastOrDefault(IsSummaryRow);
            if (summaryRow != null)
            {
                summaryRow.mileageTotal = runningTotal;
            }

            LastTyreOperation = orderedOperations.LastOrDefault();

            RecalculateCurrentTyreMileageTotal();
            OnPropertyChanged(nameof(TyreOperations));
            OnPropertyChanged(nameof(LastTyreOperation));
            OnPropertyChanged(nameof(LastTyreOperationRemoveDateDisplay));
        }
        public void ResetCurrentTyreOperationForm()
        {
            CurrentTyreOperation = new TyreOperation();
            HasPendingTechnicalOperation = false;

            var lastRealOperation = GetLastRealTyreOperation();
            var lastTechnicalOperation = GetLastTechnicalOperation();

            if (lastTechnicalOperation != null)
            {
                HasPendingTechnicalOperation = true;
                CurrentTyreOperation.mileageTotal = lastTechnicalOperation.mileageTotal;
                CurrentTyreOperation.replacementReason = lastTechnicalOperation.replacementReason;

                if (lastRealOperation?.removeDate != null)
                {
                    CurrentTyreOperation.removeDate = lastRealOperation.removeDate;
                }
            }
            else if (lastRealOperation != null)
            {
                CurrentTyreOperation.trolleybusInventoryNumber = lastRealOperation.trolleybusInventoryNumber;
                CurrentTyreOperation.installPosition = lastRealOperation.installPosition;
            }

            OnPropertyChanged(nameof(CurrentTyreOperation));
            RecalculateCurrentTyreMileageTotal();
            OnPropertyChanged(nameof(CurrentTyreMileagePeriodText));
            OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
        }
        public void ClearTyreSelection()
        {
            TyreSearchText = string.Empty;
            SelectedTyre = null;
            LastTyreOperation = null;
            TyreOperations.Clear();
            CurrentTyreOperation = new TyreOperation();

            OnPropertyChanged(nameof(TyreSearchText));
            OnPropertyChanged(nameof(CurrentTyreOperation));
        }
        public bool HasSelectedTyre()
        {
            return SelectedTyre != null;
        }
        public static string NormalizeTyreNumber(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return string.Empty;

            return value.Trim().ToUpper();
        }
        private static bool IsSummaryRow(TyreOperation operation)
        {
            return operation != null
                && string.IsNullOrWhiteSpace(operation.trolleybusInventoryNumber)
                && string.IsNullOrWhiteSpace(operation.installPosition)
                && operation.installDate == null
                && operation.removeDate == null
                && operation.mileagePeriod == null
                && operation.mileageTotal != null;
        }
        private TyreOperation? GetLastTechnicalOperation()
        {
            return TyreOperations
                .Where(IsSummaryRow)
                .OrderBy(o => o.rowNo)
                .LastOrDefault();
        }
        private TyreOperation? GetLastRealTyreOperation()
        {
            return TyreOperations
                .Where(o => !IsSummaryRow(o))
                .OrderBy(o => o.rowNo)
                .LastOrDefault();
        }
        public string CurrentTyreMileagePeriodText
        {
            get => CurrentTyreOperation.mileagePeriod?.ToString("0.0").Replace('.', ',') ?? "";
            set
            {
                if (string.IsNullOrWhiteSpace(value))
                {
                    CurrentTyreOperation.mileagePeriod = null;
                }
                else
                {
                    var normalized = value.Replace('.', ',');
                    if (double.TryParse(normalized, out var parsed))
                        CurrentTyreOperation.mileagePeriod = parsed;
                }

                OnPropertyChanged();
                RecalculateCurrentTyreMileageTotal();
                OnPropertyChanged(nameof(CurrentTyreMileageTotalText));
            }
        }
        public string CurrentTyreMileageTotalText
        {
            get => CurrentTyreOperation.mileageTotal?.ToString("0.0").Replace('.', ',') ?? "";
        }
        private async Task<List<Tyre>> LoadTyresByNumbersAsync(IEnumerable<string> tyreNumbers)
        {
            var normalized = tyreNumbers
                .Select(TyreWordBucketService.NormalizeTyreNumber)
                .Distinct()
                .ToList();

            var tyres = await _dbContext.Tyres
                .Find(t => normalized.Contains(t.number))
                .ToListAsync();

            return tyres
                .OrderBy(t => TyreWordBucketService.ExtractTyrePrefix(t.number))
                .ThenBy(t => TyreWordBucketService.ExtractTyreNumericPart(t.number))
                .ToList();
        }
        private async Task<List<TyreCardExportData>> LoadTyreCardsForBucketAsync(IEnumerable<string> tyreNumbers)
        {
            var normalizedNumbers = tyreNumbers
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(TyreWordBucketService.NormalizeTyreNumber)
                .Distinct()
                .OrderBy(x => TyreWordBucketService.ExtractTyrePrefix(x))
                .ThenBy(x => TyreWordBucketService.ExtractTyreNumericPart(x))
                .ToList();

            if (normalizedNumbers.Count == 0)
                return new List<TyreCardExportData>();

            var tyres = await _dbContext.Tyres
                .Find(t => normalizedNumbers.Contains(t.number))
                .ToListAsync();

            var orderedTyres = tyres
                .OrderBy(t => TyreWordBucketService.ExtractTyrePrefix(t.number))
                .ThenBy(t => TyreWordBucketService.ExtractTyreNumericPart(t.number))
                .ToList();

            var result = new List<TyreCardExportData>();

            foreach (var tyre in orderedTyres)
            {
                var operations = await _dbContext.GetTyreOperationsAsync(tyre.id);

                result.Add(new TyreCardExportData
                {
                    Tyre = tyre,
                    Operations = operations
                        .OrderBy(o => o.rowNo)
                        .ToList()
                });
            }

            return result;
        }
        private List<string> LoadBucketTyresFromMeta(string metaFilePath)
        {
            try
            {
                if (!File.Exists(metaFilePath))
                    return new List<string>();

                var json = File.ReadAllText(metaFilePath);
                var data = JsonSerializer.Deserialize<List<string>>(json);

                return data?
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Select(TyreWordBucketService.NormalizeTyreNumber)
                    .Distinct()
                    .OrderBy(x => TyreWordBucketService.ExtractTyrePrefix(x))
                    .ThenBy(x => TyreWordBucketService.ExtractTyreNumericPart(x))
                    .ToList()
                    ?? new List<string>();
            }
            catch
            {
                return new List<string>();
            }
        }
        private void SaveBucketTyresToMeta(string metaFilePath, IEnumerable<string> tyreNumbers)
        {
            var normalized = tyreNumbers
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(TyreWordBucketService.NormalizeTyreNumber)
                .Distinct()
                .OrderBy(x => TyreWordBucketService.ExtractTyrePrefix(x))
                .ThenBy(x => TyreWordBucketService.ExtractTyreNumericPart(x))
                .ToList();

            Directory.CreateDirectory(Path.GetDirectoryName(metaFilePath)!);

            var json = JsonSerializer.Serialize(normalized, new JsonSerializerOptions
            {
                WriteIndented = true
            });

            File.WriteAllText(metaFilePath, json);
        }
        private async Task<List<Tyre>> LoadAllTyresAsync()
        {
            var tyres = await _dbContext.Tyres
                .Find(_ => true)
                .ToListAsync();

            return tyres
                .OrderBy(t => TyreWordBucketService.ExtractTyrePrefix(t.number))
                .ThenBy(t => TyreWordBucketService.ExtractTyreNumericPart(t.number))
                .ToList();
        }
        public async Task<string> ExportTyresToWordAsync()
        {
            var rawInput = TyreExportNumbersText?.Trim();

            if (string.IsNullOrWhiteSpace(rawInput))
                throw new Exception("Введіть номер шини.");

            var tyreNumbers = TyreWordBucketService.ParseTyreInput(rawInput);
            var requestedTyres = await LoadTyresByNumbersAsync(tyreNumbers);

            if (requestedTyres.Count == 0)
                throw new Exception("Жодної шини за введеними номерами не знайдено.");

            var foundNumbers = requestedTyres
                .Select(t => TyreWordBucketService.NormalizeTyreNumber(t.number))
                .ToHashSet();

            var missingNumbers = tyreNumbers
                .Select(TyreWordBucketService.NormalizeTyreNumber)
                .Where(n => !foundNumbers.Contains(n))
                .ToList();

            if (missingNumbers.Count > 0)
            {
                throw new Exception(
                    "У базі не знайдено такі шини:\n" +
                    string.Join(", ", missingNumbers));
            }

            return await ExportTyresToWordInternalAsync(requestedTyres);
        }
        public async Task<string> ExportAllTyresToWordAsync()
        {
            var requestedTyres = await LoadAllTyresAsync();

            if (requestedTyres.Count == 0)
                throw new Exception("У базі даних немає шин для експорту.");

            return await ExportTyresToWordInternalAsync(requestedTyres);
        }
        private async Task<string> ExportTyresToWordInternalAsync(List<Tyre> requestedTyres)
        {
            string rootFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "Картки врахування шин");

            if (requestedTyres == null || requestedTyres.Count == 0)
                throw new Exception("Немає шин для експорту.");

            var targets = TyreWordBucketService.BuildBucketTargets(rootFolder, requestedTyres);

            int filesCount = 0;

            foreach (var target in targets)
            {
                var existingTyres = LoadBucketTyresFromMeta(target.MetaFilePath);

                var mergedTyres = existingTyres
                    .Union(target.RequestedTyres.Select(TyreWordBucketService.NormalizeTyreNumber))
                    .OrderBy(x => TyreWordBucketService.ExtractTyrePrefix(x))
                    .ThenBy(x => TyreWordBucketService.ExtractTyreNumericPart(x))
                    .ToList();

                var cards = await LoadTyreCardsForBucketAsync(mergedTyres);

                if (cards.Count == 0)
                    continue;

                WordTyreDocumentService.BuildTyreDocument(target.FilePath, cards);
                SaveBucketTyresToMeta(target.MetaFilePath, mergedTyres);

                filesCount++;
            }

            return $"Готово. Оновлено/створено файлів: {filesCount}";
        }
        public async Task LoadInstalledTyresCacheAsync()
        {
            IsTyresCacheLoaded = false;

            var tyres = await _dbContext.Tyres.Find(_ => true).ToListAsync();
            var operations = await _dbContext.TyreOperations.Find(_ => true).ToListAsync();

            var result = new Dictionary<string, List<string>>();
            foreach (var tyre in tyres)
            {
                var lastOperation = operations
                    .Where(o => o.tyreId == tyre.id)
                    .Where(o =>
                        !string.IsNullOrWhiteSpace(o.trolleybusInventoryNumber) &&
                        !string.IsNullOrWhiteSpace(o.installPosition) &&
                        o.installDate != null)
                    .OrderByDescending(o => o.rowNo)
                    .FirstOrDefault();

                if (lastOperation == null)
                    continue;

                if (lastOperation.removeDate != null)
                    continue;

                var trolleybusNumber = lastOperation.trolleybusInventoryNumber.Trim();

                if (!result.ContainsKey(trolleybusNumber))
                    result[trolleybusNumber] = new List<string>();

                result[trolleybusNumber].Add($"{lastOperation.installPosition}-{tyre.number}");
            }

            _installedTyresByTrolleybus = result.ToDictionary(x => x.Key, x => string.Join("\n", x.Value
                .OrderBy(v => GetTyrePositionAxleOrder(v)) 
                .ThenBy(v => GetTyrePositionSideOrder(v)) 
                .Select(v => { 
                    var parts = v.Split('-'); 
                    return parts.Length >= 2 ? $"{parts[0].PadRight(4)} {parts[1]}" : v; })) );

            IsTyresCacheLoaded = true;
        }
        private static int GetTyrePositionAxleOrder(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return 99;

            var pos = value.Split('-')[0].ToUpper();

            if (pos.Length < 2)
                return 99;

            char axle = pos[1]; 

            return axle switch
            {
                'П' => 0, 
                'С' => 1, 
                'З' => 2, 
                _ => 99
            };
        }
        private static int GetTyrePositionSideOrder(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return 99;

            var pos = value.Split('-')[0].ToUpper();

            if (pos.Length == 0)
                return 99;

            return pos[0] switch
            {
                'Л' => 0,
                'П' => 1,
                _ => 99
            };
        }
        public string GetInstalledTyresInfoFromCache(string trolleybusNumber)
        {
            if (!IsTyresCacheLoaded)
                return "Шини ще завантажуються...";

            if (string.IsNullOrWhiteSpace(trolleybusNumber))
                return "Шини не знайдено.";

            trolleybusNumber = trolleybusNumber.Trim();

            return _installedTyresByTrolleybus.TryGetValue(trolleybusNumber, out var info)
                ? info
                : "Шини не знайдено.";
        }

        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

    }
}