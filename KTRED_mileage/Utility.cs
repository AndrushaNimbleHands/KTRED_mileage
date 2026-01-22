using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Spreadsheet;

namespace KTRED_mileage
{
    public class Utility
    {
        public static TrolleybusType GetTypeFromString(string type)
        {
            var _type = type switch
            {
                "Богдан Т90110" => TrolleybusType.t90110,
                "Богдан Т90117" => TrolleybusType.t90117,
                "Богдан Т70110" => TrolleybusType.t70110,
                "ЛАЗ Е301 Д1" => TrolleybusType.laze301d1,
                "К-12.03 (службова)" => TrolleybusType.k1203,
                _ => TrolleybusType.unknown,
            };
            return _type;
        }

        public static string GetStringFromType(TrolleybusType type)
        {
            string _type = type switch
            {
                TrolleybusType.t90110 => "Богдан Т90110",
                TrolleybusType.t90117 => "Богдан Т90117",
                TrolleybusType.t70110 => "Богдан Т70110",
                TrolleybusType.laze301d1 => "ЛАЗ Е301 Д1",
                TrolleybusType.k1203 => "К-12.03 (службова)",
                TrolleybusType.unknown => "Невідомо",
                _ => "Невідомо",
            };
            return _type;
        }
        public enum TrolleybusType
        {
            t90110,
            t90117,
            t70110,
            laze301d1,
            k1203,
            unknown
        }
        public static void GetTrolleybusDataFromDB(ObservableCollection<Trolleybus> trolleybuses, ObservableCollection<TrolleybusData> trolleybusCollection)
        {
            trolleybusCollection.Clear();

            foreach (var tr in trolleybuses)
            {
                var trolleybus = new TrolleybusData
                {
                    tailNumber = tr.tailNumber,
                    type = tr.type,
                    monthMileage =tr.monthMileage,
                    to2Mileage = tr.to2Mileage,
                    sr2Mileage = tr.sr2Mileage,
                    generalMileage = tr.generalMileage,
                    nextMonthTo2 = tr.nextMonthTo2,
                    inRepair = tr.inRepair,
                    lastTo2Date = tr.lastTo2Date
                };
                trolleybusCollection.Add(trolleybus);
            }
        }
        public static void ChooseTo2Trolleybuses(ObservableCollection<TrolleybusData> trolleybusCollection)
        {
            var temp = new ObservableCollection<TrolleybusData> (trolleybusCollection);
            foreach (var tr in temp)
            {
                if (tr.to2Mileage < 16000 || tr.nextMonthTo2 == true || tr.inRepair == true)
                {
                    trolleybusCollection.RemoveAt(trolleybusCollection.IndexOf(tr));
                }
            }
        }
        public static void ChooseTo2TrueTrolleybuses(ObservableCollection<TrolleybusData> trolleybusCollection)
        {
            var temp = new ObservableCollection<TrolleybusData> (trolleybusCollection);
            trolleybusCollection.Clear();
            foreach (var tr in temp)
            {
                if (tr.nextMonthTo2 == true)
                {
                    trolleybusCollection.Add(tr);
                }
            }
        }
    }
}
