using MongoDB.Bson;
using MongoDB.Bson.Serialization.Attributes;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class JournalDay
    {
        [BsonId]
        [BsonRepresentation(BsonType.ObjectId)]
        public string id { get; private set; }

        [BsonElement("date")]
        public DateTime date { get; set; }

        public JournalDay()
        {
        }

        public JournalDay(DateTime date)
        {
            this.date = date.Date;
        }
    }
}
