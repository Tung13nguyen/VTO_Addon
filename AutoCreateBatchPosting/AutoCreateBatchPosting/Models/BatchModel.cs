using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AutoCreateBatchPosting.Models
{
    public class BatchModel
    {
        public string ItemCode { get; set; }
        public string WhsCode { get; set; }
        public double TotalNeed { get; set; }
        public string Batch { get; set; }
        public int CountByItem { get; set; }
        public string BatchAttr1 { get { return CountByItem.ToString("D4");  } }
    }

}
