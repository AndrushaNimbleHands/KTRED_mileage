using Microsoft.EntityFrameworkCore;
using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace KTRED_mileage
{
    public class JournalViewModel : INotifyPropertyChanged
    {
        private readonly MongoDbContext _dbContext;
        private readonly JournalService _journalService;

        public ObservableCollection<JournalTask> TodayTasks { get; set; }
        public ObservableCollection<JournalTask> HistoryTasks { get; set; }

        private DateTime _selectedHistoryDate;
        public DateTime SelectedHistoryDate
        {
            get => _selectedHistoryDate;
            set
            {
                _selectedHistoryDate = value.Date;
                OnPropertyChanged();
            }
        }

        public JournalViewModel()
        {
            //_dbContext = new MongoDbContext();

            //Task.Run(async () =>
            //{
            //    await _dbContext.CreateCollectionIfNotExists("JournalDays");
            //    await _dbContext.CreateCollectionIfNotExists("JournalTasks");
            //});
            _journalService = new JournalService();
            TodayTasks = new ObservableCollection<JournalTask>();
            HistoryTasks = new ObservableCollection<JournalTask>();
            SelectedHistoryDate = DateTime.Today;
        }

        public async void LoadTodayTasks()
        {
            TodayTasks.Clear();
            var tasks = await _journalService.GetTasksByDateAsync(DateTime.Today);
            foreach (var t in tasks)
                TodayTasks.Add(t);
        }

        public async void LoadHistoryTasks(DateTime date)
        {
            SelectedHistoryDate = date.Date;

            HistoryTasks.Clear();

            var tasks = await _journalService.GetTasksByDateAsync(SelectedHistoryDate);
            foreach (var t in tasks)
                HistoryTasks.Add(t);
        }

        public void AddTask()
        {
            TodayTasks.Add(new JournalTask
            {
                order = TodayTasks.Count + 1,
                text = "",
                isDone = false
            });
        }

        public async void SaveTodayTasks()
        {
            await _journalService.SaveTasksAsync(DateTime.Today, TodayTasks);
        }

        public void DeleteTask(JournalTask task)
        {
            if (task == null) return;

            TodayTasks.Remove(task);

            for (int i = 0; i < TodayTasks.Count; i++)
            {
                TodayTasks[i].order = i + 1;
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
        private void OnPropertyChanged([CallerMemberName] string name = null)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}
