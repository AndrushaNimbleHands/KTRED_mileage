using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using MongoDB.Bson.Serialization.Attributes;
using MongoDB.Bson;

namespace KTRED_mileage
{
    public class TrolleybusData
    {
        public int tailNumber { get; set; }
        public string type { get; set; }
        public double monthMileage { get; set; }
        public double to2Mileage { get; set; }
        public double sr2Mileage { get; set; }
        public double generalMileage { get; set; }
        public bool nextMonthTo2 {  get; set; }
        public bool inRepair {  get; set; }
        public DateTime lastTo2Date { get; set; }
      }
}
