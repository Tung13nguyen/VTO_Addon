using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Zebra.Sdk.Comm;
using Zebra.Sdk.Printer;

namespace LabelPrintQRCode
{
    public class PrintProgress
    {
        private static string _ZPLNameLine1 = "^FT235,120^A0N,31,30^FH\\^CI28^FD{0}^FS^CI27";
        private static string _ZPLNameLine2 = "^FT235,150^A0N,31,30^FH\\^CI28^FD{0}^FS^CI27";
        private static int _LengthNameLine0 = 20;
        private static int _LengthName = 70;

        public static string GetPrinterCodeFromForms(string typeEx)
        {
            string printerCode = string.Empty;

            foreach (SAPbouiCOM.IForm form in Application.SBO_Application.Forms)
            {
                if (form == null) continue;

                if (form.TypeEx == typeEx)
                {
                    foreach (SAPbouiCOM.Item item in form.Items)
                    {
                        if (item.UniqueID == "U_NEC_Printer")
                        {
                            SAPbouiCOM.ComboBox cbb_LabelPrint = ((SAPbouiCOM.ComboBox)(item.Specific));

                            if (cbb_LabelPrint != null && cbb_LabelPrint.Selected != null && !string.IsNullOrWhiteSpace(cbb_LabelPrint.Selected.Value))
                                printerCode = cbb_LabelPrint.Selected.Value;

                            break;
                        }
                    }

                    break;
                }
            }

            return printerCode;
        }

        public static string GetDocEntry(SAPbobsCOM.Recordset recordSet
            , string strQuery, out string printerCode)
        {
            recordSet.DoQuery(strQuery);

            if (recordSet.RecordCount > 0)
            {
                recordSet.MoveFirst();
                printerCode = recordSet.Fields.Item("U_NEC_Printer").Value.ToString();
                return recordSet.Fields.Item("DocEntry").Value.ToString();
            }
            else
            {
                printerCode = string.Empty;
                return null;
            }
        }

        public static List<LabelItemPrintModel> GetItemPrintModel(SAPbobsCOM.Recordset recordSet
            , string strQuery)
        {
            recordSet.DoQuery(strQuery);

            List<LabelItemPrintModel> labelItemPrintModels = new List<LabelItemPrintModel>();
            LabelItemPrintModel labelItemPrintModel;

            if (recordSet.RecordCount > 0)
            {
                recordSet.MoveFirst();

                for (int i = 0; i < recordSet.RecordCount; i++)
                {
                    labelItemPrintModel = new LabelItemPrintModel();
                    labelItemPrintModel.Code = recordSet.Fields.Item("Code").Value.ToString();
                    labelItemPrintModel.Name = recordSet.Fields.Item("Name").Value.ToString();
                    labelItemPrintModel.Batch = recordSet.Fields.Item("Batch").Value.ToString();
                    labelItemPrintModel.ReceiptDate = ((DateTime)recordSet.Fields.Item("ReceiptDate").Value).ToString("dd/MM/yyyy");
                    labelItemPrintModel.BoxNo = recordSet.Fields.Item("BoxNo").Value.ToString();
                    labelItemPrintModel.Quantity = recordSet.Fields.Item("Quantity").Value.ToString();
                    labelItemPrintModel.UoM = recordSet.Fields.Item("UoM").Value.ToString();

                    labelItemPrintModels.Add(labelItemPrintModel);

                    recordSet.MoveNext();
                }
            }

            return labelItemPrintModels;

        }

        public static string Print(SAPbobsCOM.Recordset recordSet, List<LabelItemPrintModel> labelItemPrintModels, string printerCode)
        {
            if (labelItemPrintModels == null || labelItemPrintModels.Count <= 0)
                return "There is no data to print.";

            string strQuery = string.Format("Select U_NEC_IP, U_NEC_Port From [@NEC_OPRT] Where Code = '{0}'", printerCode);

            recordSet.DoQuery(strQuery);

            if (recordSet.RecordCount <= 0)
            {
                return string.Format("Cannot get printer IP/Port from printer code: '{0}'.", printerCode);
            }

            string strPrinterIP, strPrinterPort;
            int printerPort;

            recordSet.MoveFirst();

            strPrinterIP = recordSet.Fields.Item("U_NEC_IP").Value.ToString();
            strPrinterPort = recordSet.Fields.Item("U_NEC_Port").Value.ToString();

            if (string.IsNullOrWhiteSpace(strPrinterIP))
                return "Printer IP can not be empty.";

            if (string.IsNullOrWhiteSpace(strPrinterPort))
                return "Printer Port can not be empty.";

            if (!int.TryParse(strPrinterPort, out printerPort))
                return "Printer Port must be numeric.";

            return Printing(labelItemPrintModels, strPrinterIP, printerPort);
            //File file;

            //return "Print successfully.";
        }

        private static string Printing(List<LabelItemPrintModel> labelItemPrintModels, string printerIP, int printerPort)
        {
            Connection connection = null;
            String result = string.Empty;

            try
            {
                string strValueCode, layout; strValueCode = layout = string.Empty;

                connection = new TcpConnection(printerIP, printerPort);
                connection.Open();

                ZebraPrinter printer = ZebraPrinterFactory.GetInstance(PrinterLanguage.ZPL, connection);

                //PrinterStatus printerStatus = printer.GetCurrentStatus();

                //// loop while printing until print is complete or there is an error
                //while ((printerStatus.numberOfFormatsInReceiveBuffer > 0) && (printerStatus.isReadyToPrint))
                //{
                //    printerStatus = printer.GetCurrentStatus();
                //}

                result = CheckStatus(printer);

                if (!string.IsNullOrWhiteSpace(result))
                    return result;

                if (File.Exists(@"Templates\QRCodeLabel.txt"))
                    strValueCode = File.ReadAllText(@"Templates\QRCodeLabel.txt", Encoding.UTF8);

                foreach (LabelItemPrintModel item in labelItemPrintModels)
                {
                    layout = strValueCode;
                    if (item.Name.Length > _LengthName)
                    {
                        string line1 = string.Format(_ZPLNameLine1, item.Name.Substring(20, item.Name.Length - 20));
                        string line2 = string.Format(_ZPLNameLine2, item.Name.Substring(46, item.Name.Length - 46));

                        layout = layout.Replace("[NameLine1]", line1);
                        layout = layout.Replace("[NameLine2]", line2);
                    }
                    else if (item.Name.Length > _LengthNameLine0)
                    {
                        string line1 = string.Format(_ZPLNameLine1, item.Name.Substring(20, item.Name.Length - 20));
                        layout = layout.Replace("[NameLine1]", line1);
                        layout = layout.Replace("[NameLine2]", "");
                    }
                    else
                    {
                        layout = layout.Replace("[NameLine1]", "");
                        layout = layout.Replace("[NameLine2]", "");
                    }

                    layout = string.Format(layout, item.Code, item.Name.Substring(0, item.Name.Length > 20 ? 20 : item.Name.Length), item.Batch, item.ReceiptDate, item.BoxNo, item.Quantity, item.UoM, string.Format("{0}/{1}", item.Code, item.Batch));

                    printer.Connection.Write(Encoding.UTF8.GetBytes(layout));
                }

                result = "Print successfully.";

            }
            catch (Exception ex)
            {
                result = "Unable to get printer. Error detail: " + ex.Message;
            }
            finally
            {
                if (connection != null)
                {
                    try
                    {
                        connection.Close();
                    }
                    catch (ConnectionException) { }
                }

            }

            return result;
        }

        private static string CheckStatus(ZebraPrinter printer)
        {
            PrinterStatus printerStatus = null;
            String result = string.Empty;

            try
            {
                printerStatus = printer.GetCurrentStatus();
            }
            catch (ConnectionException ex)
            {
                result = "Error getting status from printer: " + ex.Message;
            }

            if (printerStatus == null)
            {
                result = "Unable to get status.";
            }
            else if (printerStatus.isReadyToPrint)
            {
                result = string.Empty;
            }
            else if (printerStatus.isPaused)
            {
                result = "Cannot Print because the printer is paused.";
            }
            else if (printerStatus.isHeadOpen)
            {
                result = "Cannot Print because the printer head is open.";
            }
            else if (printerStatus.isPaperOut)
            {
                result = "Cannot Print because the paper is out.";
            }
            else
            {
                result = "Cannot Print.";
            }

            return result;
        }
    }
}
