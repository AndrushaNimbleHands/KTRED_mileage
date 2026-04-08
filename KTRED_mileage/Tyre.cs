using MongoDB.Bson;
using MongoDB.Bson.Serialization.Attributes;
using System;

namespace KTRED_mileage
{
    public class Tyre
    {
        [BsonId]
        [BsonRepresentation(BsonType.ObjectId)]
        public string id { get; private set; }

        [BsonElement("number")]
        public string number { get; set; }

        [BsonElement("condition")]
        public string condition { get; set; }

        [BsonElement("size")]
        public string size { get; set; }

        [BsonElement("model")]
        public string model { get; set; }

        [BsonElement("sort")]
        public string sort { get; set; }

        [BsonElement("serialNumber")]
        public string serialNumber { get; set; }

        [BsonElement("createdAt")]
        public DateTime createdAt { get; set; }

        [BsonElement("updatedAt")]
        public DateTime updatedAt { get; set; }

        public Tyre()
        {
            createdAt = DateTime.Now;
            updatedAt = DateTime.Now;
        }
    }
}