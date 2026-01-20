using System.Collections.ObjectModel;
using System.Threading.Tasks;
using System.Windows.Input;
using MongoDB.Driver;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using GalaSoft.MvvmLight.Command;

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


        public TrolleybusType? SelectedTrolleybusType
        {
            get => _selectedTrolleybusType;
            set
            {
                _selectedTrolleybusType = value;
                OnPropertyChanged(nameof(SelectedTrolleybusType));
            }
        }

        private string _searchText;
        private int? _selectedTrolleybus;
        private bool _isSelectingItem = false;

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

        public ICommand LoadTrolleybusesCommand { get; }
        public ICommand AddTrolleybusesCommand { get; }
        public ICommand LoadTrolleybusTypesAsyncCommand { get; }

        public MainViewModel()
        {
            _dbContext = new MongoDbContext();
            Trolleybuses = new ObservableCollection<Trolleybus>();

            //Task.Run(async () => await _dbContext.CreateCollectionIfNotExists("Trolleybuses"));
            //Task.Run(async () => await _dbContext.CreateCollectionIfNotExists("TrolleybusTypes"));
            TrolleybusNumbers = new ObservableCollection<int>();
            TrolleybusCollection = new ObservableCollection<TrolleybusData>();
            TrolleybusTypes = new ObservableCollection<TrolleybusType>();
            TrolleybusTypeNames = new ObservableCollection<string>();
            _ = LoadTrolleybusesNumbersAsync();
            _ = LoadTrolleybusesAsync();
            _ = LoadTrolleybusTypesAsync();
            _ = LoadTrolleybusTypeNamesAsync();
            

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
            foreach (var type in TrolleybusTypes)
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

        private void FilterTrolleybusNumbers()
        {
            if (int.TryParse(SearchText, out int searchNumber))
            {
                var filtered = TrolleybusNumbers.
                    Where(n => n.ToString().
                    Contains(searchNumber.ToString())).ToList();
                TrolleybusNumbers.Clear();
                foreach (var number in filtered)
                {
                    TrolleybusNumbers.Add(number);
                }
            }
            else
            {
                _ = LoadTrolleybusesNumbersAsync();

            }
        }
        public async Task<bool> IsTrolleybusTypeExists(string typeName)
        {
            var existingType = await _dbContext.TrolleybusTypes
                .Find(t => t.typeName == typeName)
                .FirstOrDefaultAsync();

            return existingType != null;
        }

        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
