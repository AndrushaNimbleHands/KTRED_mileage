using Microsoft.EntityFrameworkCore;
using MongoDB.Bson;
using MongoDB.Driver;
using MongoDB.Driver.Core.Configuration;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class MongoDbContext
    {
        private readonly IMongoDatabase _database;

       
        public IMongoCollection<TrolleybusType> TrolleybusTypes => _database.GetCollection<TrolleybusType>("TrolleybusTypes");
        public IMongoCollection<Trolleybus> Trolleybuses => _database.GetCollection<Trolleybus>("Trolleybuses");
        public IMongoCollection<JournalDay> JournalDays => _database.GetCollection<JournalDay>("JournalDays");
        public IMongoCollection<JournalTask> JournalTasks => _database.GetCollection<JournalTask>("JournalTasks");

        public MongoDbContext()
        {
            var client = new MongoClient("mongodb+srv://anastasia:qwerty1!@ktred.mvtd9.mongodb.net/?retryWrites=true&w=majority&appName=KTRED"); 
            _database = client.GetDatabase("KTRED");
            
        }
        public async Task CreateCollectionIfNotExists(string collectionName)
        {
            var collections = await _database.ListCollectionNames().ToListAsync();

            if (!collections.Contains(collectionName))
            {
                await _database.CreateCollectionAsync(collectionName);
                Console.WriteLine($"Колекція '{collectionName}' створена успішно.");
            }
        }

        public async Task<List<int>> GetTrolleybusNumbersAsync()
        {
            var trolleybuses = await Trolleybuses.Find(_ => true).ToListAsync();
            trolleybuses = trolleybuses.OrderBy(t => t.tailNumber).ToList();
            return trolleybuses.ConvertAll(tb => tb.tailNumber);
        }


    }
}
