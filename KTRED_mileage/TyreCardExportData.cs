using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public sealed class TyreCardExportData
    {
        public Tyre Tyre { get; set; } = null!;
        public List<TyreOperation> Operations { get; set; } = new();
    }
}
