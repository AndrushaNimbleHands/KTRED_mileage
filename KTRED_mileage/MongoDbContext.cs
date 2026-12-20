using MongoDB.Driver;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DotNetEnv;
using System.IO;

namespace KTRED_mileage
{
    public class MongoDbContext
    {
        private readonly IMongoDatabase _database;

        public IMongoCollection<TrolleybusType> TrolleybusTypes => _database.GetCollection<TrolleybusType>("TrolleybusTypes");
        public IMongoCollection<Trolleybus> Trolleybuses => _database.GetCollection<Trolleybus>("Trolleybuses");
        public IMongoCollection<JournalDay> JournalDays => _database.GetCollection<JournalDay>("JournalDays");
        public IMongoCollection<JournalTask> JournalTasks => _database.GetCollection<JournalTask>("JournalTasks");
        public IMongoCollection<Tyre> Tyres => _database.GetCollection<Tyre>("Tyres");
        public IMongoCollection<TyreOperation> TyreOperations => _database.GetCollection<TyreOperation>("TyreOperations");

        public MongoDbContext()
        {
            Env.Load(Path.Combine(AppContext.BaseDirectory, ".env"));

            string connectionString =
                Environment.GetEnvironmentVariable("MONGODB_CONNECTION_STRING")
                ?? throw new InvalidOperationException(
                "MongoDB connection string is missing.");

            var mongoUrl = new MongoUrl(connectionString);

            string databaseName =
                mongoUrl.DatabaseName
                ?? Environment.GetEnvironmentVariable("MONGODB_DATABASE")
                ?? "KTRED";

            var client = new MongoClient(mongoUrl);
            _database = client.GetDatabase(databaseName);
        }


        public async Task CreateCollectionIfNotExists(string collectionName)
        {
            if (string.IsNullOrWhiteSpace(collectionName))
                return;

            var collections = await _database.ListCollectionNames().ToListAsync();

            if (!collections.Contains(collectionName))
            {
                await _database.CreateCollectionAsync(collectionName);
            }
        }
        public async Task<List<int>> GetTrolleybusNumbersAsync()
        {
            var trolleybuses = await Trolleybuses.Find(_ => true).ToListAsync();
            return trolleybuses
                .OrderBy(t => t.tailNumber)
                .Select(t => t.tailNumber)
                .ToList();
        }
        public async Task<Tyre?> GetTyreByNumberAsync(string number)
        {
            if (string.IsNullOrWhiteSpace(number))
                return null;

            return await Tyres
                .Find(t => t.number == number.Trim())
                .FirstOrDefaultAsync();
        }
        public async Task<List<TyreOperation>> GetTyreOperationsAsync(string tyreId)
        {
            return await TyreOperations
                .Find(o => o.tyreId == tyreId)
                .SortBy(o => o.rowNo)
                .ToListAsync();
        }
        public async Task<TyreOperation?> GetLastTyreOperationAsync(string tyreId)
        {
            return await TyreOperations
                .Find(o => o.tyreId == tyreId)
                .SortByDescending(o => o.rowNo)
                .FirstOrDefaultAsync();
        }
        public async Task AddTyreAsync(Tyre tyre)
        {
            tyre.createdAt = DateTime.Now.ToLocalTime();
            tyre.updatedAt = DateTime.Now.ToLocalTime();
            await Tyres.InsertOneAsync(tyre);
        }
        public async Task AddTyreOperationAsync(TyreOperation operation)
        {
            operation.createdAt = DateTime.Now.ToLocalTime();
            operation.updatedAt = DateTime.Now.ToLocalTime();
            await TyreOperations.InsertOneAsync(operation);
        }
        public async Task<Tyre?> UpdateTyreAsync(Tyre tyre)
        {
            if (tyre == null || string.IsNullOrWhiteSpace(tyre.id))
                return null;

            tyre.updatedAt = DateTime.Now;

            var update = Builders<Tyre>.Update.Combine(
                Builders<Tyre>.Update.Set(t => t.condition, tyre.condition),
                Builders<Tyre>.Update.Set(t => t.size, tyre.size),
                Builders<Tyre>.Update.Set(t => t.model, tyre.model),
                Builders<Tyre>.Update.Set(t => t.sort, tyre.sort),
                Builders<Tyre>.Update.Set(t => t.serialNumber, tyre.serialNumber),
                Builders<Tyre>.Update.Set(t => t.updatedAt, tyre.updatedAt)
            );

            return await Tyres.FindOneAndUpdateAsync(
                Builders<Tyre>.Filter.Eq(t => t.id, tyre.id),
                update,
                new FindOneAndUpdateOptions<Tyre>
                {
                    ReturnDocument = ReturnDocument.After,
                    IsUpsert = false
                });
        }
        public async Task<TyreOperation?> UpdateTyreOperationAsync(TyreOperation operation)
        {
            if (operation == null || string.IsNullOrWhiteSpace(operation.id))
                return null;

            operation.updatedAt = DateTime.Now;

            var installDate = operation.installDate?.ToLocalTime();
            var removeDate = operation.removeDate?.ToLocalTime();

            var update = Builders<TyreOperation>.Update.Combine(
                Builders<TyreOperation>.Update.Set(o => o.rowNo, operation.rowNo),
                Builders<TyreOperation>.Update.Set(o => o.trolleybusInventoryNumber, operation.trolleybusInventoryNumber),
                Builders<TyreOperation>.Update.Set(o => o.installPosition, operation.installPosition),
                Builders<TyreOperation>.Update.Set(o => o.installDate, installDate),
                Builders<TyreOperation>.Update.Set(o => o.removeDate, removeDate),
                Builders<TyreOperation>.Update.Set(o => o.mileagePeriod, operation.mileagePeriod),
                Builders<TyreOperation>.Update.Set(o => o.mileageTotal, operation.mileageTotal),
                Builders<TyreOperation>.Update.Set(o => o.replacementReason, operation.replacementReason),
                Builders<TyreOperation>.Update.Set(o => o.updatedAt, operation.updatedAt)
            );

            return await TyreOperations.FindOneAndUpdateAsync(
                Builders<TyreOperation>.Filter.Eq(o => o.id, operation.id),
                update,
                new FindOneAndUpdateOptions<TyreOperation>
                {
                    ReturnDocument = ReturnDocument.After,
                    IsUpsert = false
                });
        }
        public async Task<bool> TyreExistsAsync(string number)
        {
            if (string.IsNullOrWhiteSpace(number))
                return false;

            var existingTyre = await Tyres
                .Find(t => t.number == number.Trim())
                .FirstOrDefaultAsync();

            return existingTyre != null;
        }
        public async Task<bool> TyreOperationExistsAsync(string tyreId, int rowNo)
        {
            if (string.IsNullOrWhiteSpace(tyreId))
                return false;

            var existingOperation = await TyreOperations
                .Find(o => o.tyreId == tyreId && o.rowNo == rowNo)
                .FirstOrDefaultAsync();

            return existingOperation != null;
        }
        public async Task<Tyre?> GetLastCreatedTyreAsync()
        {
            return await Tyres
                .Find(_ => true)
                .SortByDescending(t => t.createdAt)
                .FirstOrDefaultAsync();
        }
        public async Task DeleteTyreOperationAsync(string operationId)
        {
            if (string.IsNullOrWhiteSpace(operationId))
                return;

            await TyreOperations.DeleteOneAsync(
                Builders<TyreOperation>.Filter.Eq(o => o.id, operationId));
        }
    }
}
