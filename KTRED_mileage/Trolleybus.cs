using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using MongoDB.Bson.Serialization.Attributes;
using MongoDB.Bson;
using static KTRED_mileage.Utility;

namespace KTRED_mileage
{
    public class Trolleybus
    {
        [BsonId]
        [BsonRepresentation(BsonType.ObjectId)]
        public string id { get; private set; }
        [BsonElement("tailNumber")]
        public int tailNumber { get; set; }
        [BsonElement("inventoryNumber") ]
        public string inventoryNumber { get; set; }
        [BsonElement("startDate")]
        public DateTime startDate { get; set; }
        [BsonElement("lastEditDate")]
        public DateTime lastEditDate { get; set; }
        [BsonElement("lastTo2Date")]
        public DateTime lastTo2Date { get; set; }
        [BsonElement("lastSr2Date")]
        public DateTime lastSr2Date { get; set; }
        [BsonElement("type")]
        public string type { get; set; }
        [BsonElement("monthMileage")]
        public double monthMileage { get; set; }
        [BsonElement("to2Mileage")]
        public double to2Mileage { get; set; }
        [BsonElement("sr2Mileage")]
        public double sr2Mileage { get; set; }
        [BsonElement("generalMileage")]
        public double generalMileage { get; set; }
        [BsonElement("nextMonthTo2")]
        public bool nextMonthTo2 { get; set; }
        [BsonElement("inRepair")]
        public bool inRepair { get; set; }

        [BsonIgnore]
        public string status
        {
            get
            {
                if (inRepair)
                    return "В ремонті";

                if (nextMonthTo2)
                    return "ТО-2";

                return "Справний";
            }
        }

        public Trolleybus()
        {

        }


        public Trolleybus(int tailNumber, string inventoryNumber, DateTime startDate, string type)
        {
            this.tailNumber = tailNumber;
            this.inventoryNumber = inventoryNumber;
            this.startDate = startDate;
            this.type = type;
            monthMileage = 0;
            to2Mileage = 0;
            sr2Mileage = 0;
            generalMileage = 0;
            lastEditDate = DateTime.Now;
            nextMonthTo2 = false;
            inRepair = false;
        }

        public Trolleybus(int tailNumber, 
            string inventoryNumber, 
            DateTime startDate, 
            double monthMileage, 
            double to2Mileage, 
            double sr2Mileage, 
            double generalMileage,
            DateTime lastTo2Date,
            DateTime lastSr2Date,
            string type)
        {
            this.tailNumber = tailNumber;
            this.inventoryNumber = inventoryNumber;
            this.startDate = startDate;
            this.type = type;
            this.monthMileage = monthMileage;
            this.to2Mileage = to2Mileage;
            this.sr2Mileage = sr2Mileage;
            this.generalMileage = generalMileage;
            lastEditDate = DateTime.Now;
            this.lastTo2Date = lastTo2Date;
            this.lastSr2Date = lastSr2Date;
            nextMonthTo2 = false;
            inRepair = false;
        }
    }
}
