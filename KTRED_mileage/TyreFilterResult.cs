using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public class TyreFilterResult
    {
        public string TyreId { get; set; } = "";

        public string Number { get; set; } = "";
        public string SerialNumber { get; set; } = "";
        public string Model { get; set; } = "";
        public string Size { get; set; } = "";
        public string Sort { get; set; } = "";
        public string Condition { get; set; } = "";

        public DateTime? FirstInstallDate { get; set; }

        public bool IsScrap { get; set; }
        public bool IsInstalled { get; set; }
        public bool HasInstallHistory { get; set; }

        public string InstallStatus { get; set; } = "";

        public string LastTrolleybus { get; set; } = "";
        public string LastPosition { get; set; } = "";

        public double? TotalMileage { get; set; }
    }
}
