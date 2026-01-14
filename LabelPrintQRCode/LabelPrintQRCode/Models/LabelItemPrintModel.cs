using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace LabelPrintQRCode
{
    public class LabelItemPrintModel
    {
        public LabelItemPrintModel()
        {
            Code = Name = Batch = ReceiptDate = BoxNo = Quantity = UoM = string.Empty;
        }
        public LabelItemPrintModel(string code
            , string name
            , string batch
            , string receiptDate
            , string boxNo
            , string quantity
            , string uoM
            )
        {
            Code = code;
            Name = name;
            Batch = batch;
            ReceiptDate = receiptDate;
            BoxNo = boxNo;
            Quantity = quantity;
            UoM = uoM;
        }
        public string Code { get; set; }
        public string Name { get; set; }
        public string Batch { get; set; }
        public string ReceiptDate { get; set; }
        public string BoxNo { get; set; }
        public string Quantity { get; set; }
        public string UoM { get; set; }
    }
}
