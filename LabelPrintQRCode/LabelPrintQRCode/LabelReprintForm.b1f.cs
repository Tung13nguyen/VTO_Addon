using SAPbouiCOM;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Xml;

namespace LabelPrintQRCode
{
    [FormAttribute("LabelPrintQRCode.LabelReprintForm", "LabelReprintForm.b1f")]
    class LabelReprintForm : UserFormBase
    {
        private static IForm oForm = null;
        private SAPbobsCOM.Recordset _Recordset;

        private EditText edt_ItemCode;
        private EditText edt_ItemName;
        private ComboBox cbb_Batch;
        private EditText edt_ReceiptDate;
        private EditText edt_BoxNo;
        private ComboBox cbb_Warehouse;
        private EditText edt_InStock;
        private EditText edt_UoM;
        private Button btn_Print;
        private Button btn_Cancel;
        private ComboBox cbb_LabelPrinter;

        public LabelReprintForm()
        {

        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            _Recordset = (SAPbobsCOM.Recordset)Program.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            this.InitializeItems();
            this.OnCustomInitialize();

        }

        private void InitializeItems()
        {
            this.edt_ItemCode = ((SAPbouiCOM.EditText)(this.GetItem("Item_1").Specific));
            this.edt_ItemCode.ChooseFromListBefore += this.Edt_ItemCode_ChooseFromListBefore;
            this.edt_ItemCode.ChooseFromListAfter += this.Edt_ItemCode_ChooseFromListAfter;
            this.edt_ItemName = ((SAPbouiCOM.EditText)(this.GetItem("Item_3").Specific));

            this.cbb_Batch = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_5").Specific));
            this.cbb_Batch.ExpandType = BoExpandType.et_DescriptionOnly;
            this.cbb_Batch.Item.DisplayDesc = true;
            this.cbb_Batch.ComboSelectAfter += Cbb_Batch_ComboSelectAfter;

            this.edt_ReceiptDate = ((SAPbouiCOM.EditText)(this.GetItem("Item_10").Specific));
            this.edt_BoxNo = ((SAPbouiCOM.EditText)(this.GetItem("Item_11").Specific));
            this.edt_InStock = ((SAPbouiCOM.EditText)(this.GetItem("Item_13").Specific));

            this.cbb_Warehouse = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_12").Specific));
            this.cbb_Warehouse.ExpandType = BoExpandType.et_DescriptionOnly;
            this.cbb_Warehouse.Item.DisplayDesc = true;
            this.cbb_Warehouse.ComboSelectAfter += Cbb_Warehouse_ComboSelectAfter;

            this.edt_UoM = ((SAPbouiCOM.EditText)(this.GetItem("Item_15").Specific));

            this.edt_ItemName.Item.Enabled = edt_ReceiptDate.Item.Enabled = edt_BoxNo.Item.Enabled = edt_InStock.Item.Enabled = edt_UoM.Item.Enabled = false;

            this.btn_Print = ((SAPbouiCOM.Button)(this.GetItem("Item_17").Specific));
            this.btn_Cancel = ((SAPbouiCOM.Button)(this.GetItem("Item_18").Specific));

            this.cbb_LabelPrinter = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_19").Specific));
            this.cbb_LabelPrinter.ExpandType = BoExpandType.et_DescriptionOnly;
            this.cbb_LabelPrinter.Item.DisplayDesc = true;

            this.btn_Print.ClickAfter += Btn_Print_ClickAfter;
            this.btn_Cancel.ClickBefore += Btn_Cancel_ClickBefore;
        }

        private void Btn_Print_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            try
            {
                LabelItemPrintModel labelItemPrintModel = new LabelItemPrintModel(edt_ItemCode.Value
                   , edt_ItemName.Value
                   , cbb_Batch.Selected != null ? cbb_Batch.Selected.Description : ""
                   , edt_ReceiptDate.Value
                   , edt_BoxNo.Value
                   , edt_InStock.Value
                   , edt_UoM.Value);

                if (string.IsNullOrWhiteSpace(labelItemPrintModel.Code))
                {
                    SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Select Item Code Please !");
                }
                else
                if (string.IsNullOrWhiteSpace(labelItemPrintModel.Name) || string.IsNullOrWhiteSpace(labelItemPrintModel.Batch) || string.IsNullOrWhiteSpace(labelItemPrintModel.ReceiptDate) || string.IsNullOrWhiteSpace(labelItemPrintModel.BoxNo) || string.IsNullOrWhiteSpace(labelItemPrintModel.Quantity))
                {
                    SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("This item is not eligible for printing.");
                }
                else if (cbb_LabelPrinter.Selected == null || string.IsNullOrWhiteSpace(cbb_LabelPrinter.Selected.Description))
                {
                    SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Select printer to print.");
                }
                else
                {
                    List<LabelItemPrintModel> labelItemPrintModels = new List<LabelItemPrintModel>();
                    labelItemPrintModels.Add(labelItemPrintModel);

                    SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(PrintProgress.Print(_Recordset, labelItemPrintModels, cbb_LabelPrinter.Selected.Description));
                }
            }
            catch (Exception ex)
            {
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Error print: " + ex.InnerException != null ? ex.InnerException.Message : ex.Message);
            }
        }

        private void Btn_Cancel_ClickBefore(object sboObject, SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            oForm.Close();
        }

        private void Cbb_Warehouse_ComboSelectAfter(object sboObject, SBOItemEventArg pVal)
        {
            Load_InStock(_Recordset, edt_ItemCode.Value);
        }

        private void Cbb_Batch_ComboSelectAfter(object sboObject, SBOItemEventArg pVal)
        {
            Load_Receipt_BoxNo(_Recordset, edt_ItemCode.Value);
            Load_CBBWarehouse(_Recordset, edt_ItemCode.Value);
        }

        private void Edt_ItemCode_ChooseFromListBefore(object sboObject, SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                ChooseFromList chooseFromList = (chooseFromList = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(pVal.FormUID).ChooseFromLists.Item("CFL_0"));

                if (chooseFromList != null)
                {
                    Conditions conditions = new ConditionsClass();
                    chooseFromList.SetConditions(conditions);
                    Condition condition = conditions.Add();
                    condition.Alias = "ItmsGrpCod";
                    condition.Operation = BoConditionOperation.co_EQUAL;
                    condition.CondVal = "101";
                    condition.Relationship = BoConditionRelationship.cr_AND;
                    condition = conditions.Add();
                    condition.Alias = "validFor";
                    condition.Operation = BoConditionOperation.co_EQUAL;
                    condition.CondVal = "Y";
                    condition.Relationship = BoConditionRelationship.cr_AND;
                    condition = conditions.Add();
                    condition.Alias = "ManBtchNum";
                    condition.Operation = BoConditionOperation.co_EQUAL;
                    condition.CondVal = "Y";
                    chooseFromList.SetConditions(conditions);
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.Message);
            }
        }

        private void Edt_ItemCode_ChooseFromListAfter(object sboObject, SBOItemEventArg pVal)
        {
            ISBOChooseFromListEventArg iSBOChooseFromListEventArg = (ISBOChooseFromListEventArg)pVal;
            DataTable selectedObjects = iSBOChooseFromListEventArg.SelectedObjects;
            if (selectedObjects != null)
            {
                oForm.Select();

                edt_ItemName.Value = selectedObjects.GetValue("ItemName", 0).ToString().Trim();
                edt_UoM.Value = selectedObjects.GetValue("InvntryUom", 0).ToString().Trim();

                LoadDetail(selectedObjects.GetValue("ItemCode", 0).ToString());
            }
        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            base.LoadAfter += Form_LoadAfter;
        }

        private void OnCustomInitialize()
        {
            Load_CBBLabelPrinter(_Recordset);
        }

        private void Form_LoadAfter(SBOItemEventArg pVal)
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(pVal.FormUID);
            oForm.EnableMenu("1281", false);
            oForm.EnableMenu("1282", false);
        }

        public void LoadDetail(string itemCode)
        {
            try
            {
                Load_CBBBatch(_Recordset, itemCode);
                Load_Receipt_BoxNo(_Recordset, itemCode);
                Load_CBBWarehouse(_Recordset, itemCode);
                Load_InStock(_Recordset, itemCode);
            }
            catch (Exception ex)
            {
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.Message);
            }
        }

        private void Load_CBBBatch(SAPbobsCOM.Recordset recordset, string itemCode)
        {
            ClearCBBBatchIteam();

            cbb_Batch.ValidValues.Add("1", " ");
            cbb_Batch.Select("1", SearchKey: BoSearchKey.psk_ByValue);

            if (string.IsNullOrWhiteSpace(itemCode)) return;

            recordset.DoQuery($"select DISTINCT BatchNum from [OIBT] where ItemCode='{itemCode}' and Quantity > 0");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();
                string strBatchNum;

                for (int _row = 0; _row < recordset.RecordCount; _row++)
                {
                    strBatchNum = recordset.Fields.Item("BatchNum").Value.ToString();
                    cbb_Batch.ValidValues.Add((_row + 2).ToString(), strBatchNum);
                    recordset.MoveNext();
                }
            }
        }

        private void ClearCBBBatchIteam()
        {
            while (cbb_Batch.ValidValues.Count > 0)
            {
                cbb_Batch.ValidValues.Remove(0, BoSearchKey.psk_Index);
            }
        }

        private void ClearCBBWarehouseIteam()
        {
            while (cbb_Warehouse.ValidValues.Count > 0)
            {
                cbb_Warehouse.ValidValues.Remove(0, BoSearchKey.psk_Index);
            }
        }

        private void Load_CBBWarehouse(SAPbobsCOM.Recordset recordset, string itemCode)
        {
            ClearCBBWarehouseIteam();

            cbb_Warehouse.ValidValues.Add("1", " ");
            cbb_Warehouse.Select("1", SearchKey: BoSearchKey.psk_ByValue);

            if (string.IsNullOrWhiteSpace(itemCode) || cbb_Batch.Selected == null || string.IsNullOrWhiteSpace(cbb_Batch.Selected.Description)) return;

            recordset.DoQuery($"select WhsCode from [OIBT] where ItemCode = '{itemCode}' and BatchNum = '{cbb_Batch.Selected.Description}'");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();
                string strWhsCode;

                for (int _row = 0; _row < recordset.RecordCount; _row++)
                {
                    strWhsCode = recordset.Fields.Item("WhsCode").Value.ToString();
                    cbb_Warehouse.ValidValues.Add((_row + 2).ToString(), strWhsCode);
                    recordset.MoveNext();
                }
            }
        }

        private void Load_Receipt_BoxNo(SAPbobsCOM.Recordset recordset, string itemCode)
        {
            edt_ReceiptDate.Value = edt_BoxNo.Value = string.Empty;

            if (string.IsNullOrWhiteSpace(itemCode) || cbb_Batch.Selected == null || string.IsNullOrWhiteSpace(cbb_Batch.Selected.Description)) return;

            recordset.DoQuery($"select InDate, MnfSerial from [OBTN] where ItemCode='{itemCode}' and DistNumber = '{cbb_Batch.Selected.Description}'");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();

                edt_ReceiptDate.Value = DateTime.Parse(recordset.Fields.Item("InDate").Value.ToString()).ToString("dd/MM/yyyy");
                edt_BoxNo.Value = recordset.Fields.Item("MnfSerial").Value.ToString();
            }
        }

        private void Load_InStock(SAPbobsCOM.Recordset recordset, string itemCode)
        {
            edt_InStock.Value = string.Empty;

            if (string.IsNullOrWhiteSpace(itemCode) || cbb_Batch.Selected == null || string.IsNullOrWhiteSpace(cbb_Batch.Selected.Description) || cbb_Warehouse.Selected == null || string.IsNullOrWhiteSpace(cbb_Warehouse.Selected.Description)) return;

            recordset.DoQuery($"select Quantity from [OIBT] where ItemCode='{itemCode}' and BatchNum = '{cbb_Batch.Selected.Description}' and WhsCode = '{cbb_Warehouse.Selected.Description}'");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();

                edt_InStock.Value = recordset.Fields.Item("Quantity").Value.ToString();
            }
        }

        private void Load_UoM(SAPbobsCOM.Recordset recordset, string itemCode)
        {
            edt_UoM.Value = string.Empty;

            if (string.IsNullOrWhiteSpace(itemCode)) return;

            recordset.DoQuery($"select InvntryUom from [OITM] where ItemCode = '{itemCode}'");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();

                edt_UoM.Value = recordset.Fields.Item("InvntryUom").Value.ToString();
            }
        }

        private void Load_CBBLabelPrinter(SAPbobsCOM.Recordset recordset)
        {
            ClearCBBChoosePrinterIteam();

            cbb_LabelPrinter.ValidValues.Add("1", " ");
            cbb_LabelPrinter.Select("1", SearchKey: BoSearchKey.psk_ByValue);

            recordset.DoQuery($"select Code from [@NEC_OPRT]");
            if (recordset.RecordCount > 0)
            {
                recordset.MoveFirst();
                string strCode;

                for (int _row = 0; _row < recordset.RecordCount; _row++)
                {
                    strCode = recordset.Fields.Item("Code").Value.ToString();
                    cbb_LabelPrinter.ValidValues.Add((_row + 2).ToString(), strCode);
                    recordset.MoveNext();
                }
            }
        }

        private void ClearCBBChoosePrinterIteam()
        {
            while (cbb_LabelPrinter.ValidValues.Count > 0)
            {
                cbb_LabelPrinter.ValidValues.Remove(0, BoSearchKey.psk_Index);
            }
        }

    }
}