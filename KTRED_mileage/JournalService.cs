using MongoDB.Driver;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class JournalService
    {
        private readonly MongoDbContext _db;

        public JournalService()
        {
            _db = new MongoDbContext();
        }

        private async Task<JournalDay> GetOrCreateDayAsync(DateTime date)
        {
            var dayDate = date.Date;

            var day = await _db.JournalDays
                .Find(d => d.date == dayDate)
                .FirstOrDefaultAsync();

            if (day != null)
                return day;

            var newDay = new JournalDay(dayDate);
            await _db.JournalDays.InsertOneAsync(newDay);
            return newDay;
        }
        public async Task<List<JournalTask>> GetTasksByDateAsync(DateTime date)
        {
            var day = await _db.JournalDays
                .Find(d => d.date == date.Date)
                .FirstOrDefaultAsync();

            if (day == null)
                return new List<JournalTask>();

            return await _db.JournalTasks
                .Find(t => t.dayId == day.id)
                .SortBy(t => t.order)
                .ToListAsync();
        }
        public async Task SaveTasksAsync(DateTime date, IEnumerable<JournalTask> tasks)
        {
            var day = await GetOrCreateDayAsync(date);

            await _db.JournalTasks.DeleteManyAsync(t => t.dayId == day.id);
            var prepared = tasks
                .Where(t => !string.IsNullOrWhiteSpace(t.text)) 
                .Select((t, index) => new JournalTask
                {
                    dayId = day.id,
                    order = index + 1,
                    text = t.text.Trim(),
                    isDone = t.isDone
                })
                .ToList();


            if (prepared.Count > 0)
                await _db.JournalTasks.InsertManyAsync(prepared);
        }
    }
}
