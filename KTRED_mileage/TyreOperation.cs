using MongoDB.Bson;
using MongoDB.Bson.Serialization.Attributes;
using System;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace KTRED_mileage
{
    public class TyreOperation : INotifyPropertyChanged
    {
        private string _tyreId;
        private int _rowNo;
        private string _trolleybusInventoryNumber;
        private string _installPosition;
        private DateTime? _installDate;
        private DateTime? _removeDate;
        private double? _mileagePeriod;
        private double? _mileageTotal;
        private string _replacementReason;
        private DateTime _createdAt;
        private DateTime _updatedAt;

        [BsonId]
        [BsonRepresentation(BsonType.ObjectId)]
        public string id { get; private set; }

        [BsonRepresentation(BsonType.ObjectId)]
        [BsonElement("tyreId")]
        public string tyreId
        {
            get => _tyreId;
            set { _tyreId = value; OnPropertyChanged(); }
        }

        [BsonElement("rowNo")]
        public int rowNo
        {
            get => _rowNo;
            set { _rowNo = value; OnPropertyChanged(); }
        }

        [BsonElement("trolleybusInventoryNumber")]
        public string trolleybusInventoryNumber
        {
            get => _trolleybusInventoryNumber;
            set { _trolleybusInventoryNumber = value; OnPropertyChanged(); }
        }

        [BsonElement("installPosition")]
        public string installPosition
        {
            get => _installPosition;
            set { _installPosition = value; OnPropertyChanged(); }
        }

        [BsonElement("installDate")]
        public DateTime? installDate
        {
            get => _installDate;
            set { _installDate = value; OnPropertyChanged(); }
        }

        [BsonElement("removeDate")]
        public DateTime? removeDate
        {
            get => _removeDate;
            set { _removeDate = value; OnPropertyChanged(); }
        }

        [BsonElement("mileagePeriod")]
        public double? mileagePeriod
        {
            get => _mileagePeriod;
            set { _mileagePeriod = value; OnPropertyChanged(); }
        }

        [BsonElement("mileageTotal")]
        public double? mileageTotal
        {
            get => _mileageTotal;
            set { _mileageTotal = value; OnPropertyChanged(); }
        }

        [BsonElement("replacementReason")]
        public string replacementReason
        {
            get => _replacementReason;
            set { _replacementReason = value; OnPropertyChanged(); }
        }

        [BsonElement("createdAt")]
        public DateTime createdAt
        {
            get => _createdAt;
            set { _createdAt = value; OnPropertyChanged(); }
        }

        [BsonElement("updatedAt")]
        public DateTime updatedAt
        {
            get => _updatedAt;
            set { _updatedAt = value; OnPropertyChanged(); }
        }

        public TyreOperation()
        {
            createdAt = DateTime.Now;
            updatedAt = DateTime.Now;
        }

        public event PropertyChangedEventHandler PropertyChanged;

        protected void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

}