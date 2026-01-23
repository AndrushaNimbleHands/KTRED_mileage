using MongoDB.Bson;
using MongoDB.Bson.Serialization.Attributes;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class JournalTask
    {
        [BsonId]
        [BsonRepresentation(BsonType.ObjectId)]
        public string id { get; private set; }

        [BsonElement("dayId")]
        [BsonRepresentation(BsonType.ObjectId)]
        public string dayId { get; set; }

        [BsonElement("order")]
        public int order { get; set; }

        [BsonElement("text")]
        public string text { get; set; }

        [BsonElement("isDone")]
        public bool isDone { get; set; }

        public JournalTask()
        {
        }

        public JournalTask(string dayId, int order, string text)
        {
            this.dayId = dayId;
            this.order = order;
            this.text = text;
            isDone = false;
        }
    }
}
