using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;

namespace LabelPrintQRCode
{
    [FormAttribute("940", "InvnTrans_Form.b1f")]
    class InvnTrans_Form : SystemFormBase
    {
        private static SAPbouiCOM.IForm oForm = null;
        private SAPbobsCOM.Recordset _Recordset;

        public InvnTrans_Form()
        {
            _Recordset = (SAPbobsCOM.Recordset)Program.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.btn_Print = ((SAPbouiCOM.Button)(this.GetItem("Item_0").Specific));
            this.btn_Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            base.LoadAfter += Form_LoadAfter;
        }

        private SAPbouiCOM.Button btn_Print;
        private SAPbouiCOM.Button btn_Cancel;

        private void OnCustomInitialize()
        {
            btn_Print.Item.Left = btn_Cancel.Item.Left + btn_Cancel.Item.Width + 5;
            btn_Print.Item.Top = btn_Cancel.Item.Top;

            btn_Print.ClickAfter += Btn_Print_ClickAfter;
        }

        private void Form_LoadAfter(SAPbouiCOM.SBOItemEventArg pVal)
        {
            oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
        }

        private void Btn_Print_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {

                SAPbouiCOM.EditText edt_DocNum = ((SAPbouiCOM.EditText)(this.GetItem("11").Specific));
                SAPbouiCOM.EditText edt_DocDate = ((SAPbouiCOM.EditText)(this.GetItem("14").Specific));

                if (edt_DocNum == null || string.IsNullOrWhiteSpace(edt_DocNum.Value) || edt_DocDate == null || string.IsNullOrWhiteSpace(edt_DocDate.Value))
                {
                    Application.SBO_Application.MessageBox("Please select an item !");
                }
                else
                {
                    string printerCode = string.Empty;

                    List<LabelItemPrintModel> labelItemPrintModels = QueryDataToPrint(_Recordset, edt_DocNum.Value, edt_DocDate.Value, out printerCode);

                    if (string.IsNullOrWhiteSpace(printerCode))
                        printerCode = PrintProgress.GetPrinterCodeFromForms("-940");

                    if (string.IsNullOrWhiteSpace(printerCode))
                        SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Select printer to print.");
                    else
                        Application.SBO_Application.MessageBox(PrintProgress.Print(_Recordset, labelItemPrintModels, printerCode));
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox("Error print: " + ex.InnerException != null ? ex.InnerException.Message : ex.Message);
            }
        }

        private List<LabelItemPrintModel> QueryDataToPrint(SAPbobsCOM.Recordset recordSet, string docNum, string docDate, out string printerCode)
        {
            string strQuery = string.Empty;
            string docEntry = string.Empty;

            strQuery = string.Format("Select DocEntry, U_NEC_Printer From OWTR Where DocNum = '{0}' AND DocDate = '{1}'", docNum, docDate);

            docEntry = PrintProgress.GetDocEntry(_Recordset, strQuery, out printerCode);

            if (string.IsNullOrWhiteSpace(docEntry))
            {
                return null;
            }
            else
            {
                strQuery = "SELECT a.ItemCode as Code, a.Dscription as Name, d.DistNumber as Batch, d.InDate as ReceiptDate, d.MnfSerial as BoxNo, SUM(c.Quantity) as Quantity, a.unitMsr as UoM";
                strQuery += " FROM WTR1 a JOIN OITL b ON a.DocEntry = b.ApplyEntry AND a.LineNum = b.ApplyLine AND b.ApplyType = 67";
                strQuery += "   JOIN ITL1 c ON b.LogEntry = c.LogEntry";
                strQuery += "   JOIN OBTN d ON c.ItemCode = d.ItemCode AND c.SysNumber = d.SysNumber";
                strQuery += " WHERE a.DocEntry = '{0}' AND c.Quantity > 0";
                strQuery += " GROUP BY a.ItemCode, a.Dscription, d.DistNumber, d.InDate, d.MnfSerial, a.unitMsr ";

                strQuery = string.Format(strQuery, docEntry);

                return PrintProgress.GetItemPrintModel(_Recordset, strQuery);
            }
        }
    }
}
