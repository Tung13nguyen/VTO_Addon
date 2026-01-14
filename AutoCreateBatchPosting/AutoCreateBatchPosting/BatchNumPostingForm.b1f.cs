using AutoCreateBatchPosting.Models;
using SAPbobsCOM;
using SAPbouiCOM;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace AutoCreateBatchPosting
{
    [FormAttribute("42", "BatchNumPostingForm.b1f")]
    class BatchNumPostingForm : SystemFormBase
    {
        private static IForm oForm = null;
        private ProgressBar oProgressBar;
        private static readonly log4net.ILog log = log4net.LogManager.GetLogger(System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

        public BatchNumPostingForm()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.btnAutoCreate = ((SAPbouiCOM.Button)(this.GetItem("btnAutoCre").Specific));
            this.btnCreate = ((SAPbouiCOM.Button)(this.GetItem("11").Specific));

            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            base.LoadBefore += BatchNumPostingForm_LoadBefore;
            base.LoadAfter += BatchNumPostingForm_LoadAfter;
            SAPbouiCOM.Framework.Application.SBO_Application.ItemEvent += SBO_Application_ItemEvent;
        }

        private void SBO_Application_ItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            if (!this.Alive)
            {
                return;
            }

            try
            {
                if (!pVal.BeforeAction && pVal.EventType == BoEventTypes.et_FORM_ACTIVATE && (pVal.FormType == SystemConfirmFormID || pVal.FormTypeEx == SystemConfirmFormID.ToString()) && pVal.FormMode == Convert.ToInt32(BoFormMode.fm_OK_MODE) && InProcessSkipConfirmPopup)
                {
                    Form activeForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.ActiveForm;
                    if (activeForm != null && (activeForm.Type == SystemConfirmFormID || pVal.FormTypeEx == SystemConfirmFormID.ToString()) && activeForm.Mode == BoFormMode.fm_OK_MODE)
                    {
                        Button btn_Yes = (Button)activeForm.Items.Item("1").Specific;
                        if (btn_Yes != null) btn_Yes.Item.Click();
                    }
                }
            }
            catch (Exception ex)
            {
                log.Error(ex);
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.Message);
            }
        }

        private const int InventoryPostingFormID = 1474000006;
        private const string IPContentsMatrixID = "1470000022";
        private const string IPContentssMatrixBaseRefColumnID = "1470000043";
        private const int BatchesSetupFormID = 41;
        private const int SystemConfirmFormID = 0;
        private DateTime PostingDate = DateTime.MinValue;
        private int PostingNo = 0;
        private bool InProcessSkipConfirmPopup = true;
        private void BatchNumPostingForm_LoadAfter(SAPbouiCOM.SBOItemEventArg pVal)
        {
            Form activeForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.ActiveForm;

            if (activeForm != null && (activeForm.Type == InventoryPostingFormID || activeForm.TypeEx.Equals(InventoryPostingFormID)))
            {
                this.btnAutoCreate.Item.Visible = true;

                try
                {
                    PostingDate = DateTime.Today;

                    Matrix mtxContents = (Matrix)activeForm.Items.Item(IPContentsMatrixID).Specific;
                    if (mtxContents == null || mtxContents.RowCount <= 0)
                        PostingNo = 0;
                    else

                        PostingNo = int.Parse(((EditText)mtxContents.Columns.Item(IPContentssMatrixBaseRefColumnID).Cells.Item(1).Specific).Value);

                }
                catch (Exception ex)
                {

                    PostingNo = 0;
                    log.Error(ex);
                    SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.InnerException != null ? ex.InnerException.Message : ex.Message);
                }
            }



            try
            {
                oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(pVal.FormUID);

                if (this.btnAutoCreate.Item.Visible && !ValidateItemValid())
                    this.btnAutoCreate.Item.Enabled = false;
            }
            catch (Exception ex)
            {
                log.Error(ex);
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.InnerException != null ? ex.InnerException.Message : ex.Message);
            }
        }

        private void BatchNumPostingForm_LoadBefore(SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
        }

        private Button btnAutoCreate;
        private Button btnCreate;

        private void OnCustomInitialize()
        {
            btnAutoCreate.Item.Left = btnCreate.Item.Left - btnAutoCreate.Item.Width - 5;
            btnAutoCreate.Item.Top = btnCreate.Item.Top;

            btnAutoCreate.Item.Visible = false;
            btnAutoCreate.ClickAfter += BtnAutoCreate_ClickAfter;
        }

        private void BtnAutoCreate_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            if (oForm.Items.Item(3) == null || !(oForm.Items.Item(3).Specific is Matrix))
            {
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Không lấy được dòng nào để xử lý.");
                return;
            }

            if (PostingNo <= 0)
            {
                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Không lấy được số phiếu của Inventory Counting.");
                return;
            }

            oProgressBar = SAPbouiCOM.Framework.Application.SBO_Application.StatusBar.CreateProgressBar("Progress Bar Loading", 1, false);

            try
            {

                InitializationBatches();

                if (oForm != null && oForm.Mode == BoFormMode.fm_UPDATE_MODE)
                {
                    Button btnUpdate = (Button)oForm.Items.Item("1").Specific;
                    if (btnUpdate != null) btnUpdate.Item.Click();
                }

                if (!ValidateItemValid())
                {
                    this.btnAutoCreate.Item.Enabled = false;
                    this.btnCreate.Item.Enabled = false;
                }

                oProgressBar.Stop();

                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox("Auto created batches was successfully.");
            }
            catch (Exception ex)
            {
                log.Error(ex);

                oProgressBar.Stop();

                SAPbouiCOM.Framework.Application.SBO_Application.MessageBox(ex.InnerException != null ? ex.InnerException.Message : ex.Message);
            }
            finally
            {

            }
        }

        private void InitializationBatches()
        {
            InProcessSkipConfirmPopup = true;

            Matrix mtx_RowsFromDocs = (Matrix)oForm.Items.Item("3").Specific;

            List<BatchModel> batchModels = new List<BatchModel>();

            Form batchesSetupForm;
            Button bForm_btnOk;
            Button bForm_btnCancel;
            Matrix bForm_mtxCreatedBatches;

            Cell bForm_CellSel_Batch;
            Cell bForm_CellSel_Qty;
            Cell bForm_CellSel_Attr;

            if (mtx_RowsFromDocs != null)
            {
                BatchModel itemModel;
                for (int i = 1; i <= mtx_RowsFromDocs.RowCount; i++)
                {
                    itemModel = CreateItemModel(mtx_RowsFromDocs, batchModels, i);

                    if (itemModel.TotalNeed <= 0) continue;

                    mtx_RowsFromDocs.Columns.Item("1").Cells.Item(i).Click();
                    //Skip confirm save in SBO_Application_ItemEvent

                    btnCreate.Item.Click();

                    batchesSetupForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.ActiveForm;

                    if (batchesSetupForm == null || !batchesSetupForm.Visible || (batchesSetupForm.Type != BatchesSetupFormID && batchesSetupForm.TypeEx != BatchesSetupFormID.ToString()))
                        continue;

                    if (!batchesSetupForm.Selected) batchesSetupForm.Select();

                    bForm_btnOk = ((Button)(batchesSetupForm.Items.Item("1").Specific));
                    bForm_btnCancel = ((Button)(batchesSetupForm.Items.Item("2").Specific));
                    bForm_mtxCreatedBatches = ((Matrix)(batchesSetupForm.Items.Item("3").Specific));

                    bForm_CellSel_Batch = bForm_mtxCreatedBatches.Columns.Item("2").Cells.Item(1);
                    if (!((EditText)bForm_CellSel_Batch.Specific).Item.Enabled)
                        ((EditText)bForm_CellSel_Batch.Specific).Item.Enabled = true;

                    bForm_CellSel_Batch.Click();
                    ((EditText)bForm_CellSel_Batch.Specific).Value = itemModel.Batch;

                    bForm_CellSel_Qty = bForm_mtxCreatedBatches.Columns.Item("5").Cells.Item(1);
                    if (!((EditText)bForm_CellSel_Qty.Specific).Item.Enabled)
                        ((EditText)bForm_CellSel_Qty.Specific).Item.Enabled = true;

                    bForm_CellSel_Qty.Click();
                    ((EditText)bForm_CellSel_Qty.Specific).Value = itemModel.TotalNeed.ToString();

                    bForm_CellSel_Attr = bForm_mtxCreatedBatches.Columns.Item("7").Cells.Item(1);

                    if (!((EditText)bForm_CellSel_Attr.Specific).Item.Enabled)
                        ((EditText)bForm_CellSel_Attr.Specific).Item.Enabled = true;

                    bForm_CellSel_Attr.Click();
                    ((EditText)bForm_CellSel_Attr.Specific).Value = itemModel.BatchAttr1;

                    if (batchesSetupForm.Mode == BoFormMode.fm_UPDATE_MODE)
                        bForm_btnOk.Item.Click();

                    bForm_btnOk.Item.Click();

                    batchesSetupForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.ActiveForm;
                    if (batchesSetupForm != null && batchesSetupForm.Visible && (batchesSetupForm.Type == BatchesSetupFormID || batchesSetupForm.TypeEx == BatchesSetupFormID.ToString()))
                        batchesSetupForm.Close();
                }
            }

            InProcessSkipConfirmPopup = false;
        }

        private bool ValidateItemValid()
        {
            Matrix mtx_RowsFromDocs = (Matrix)oForm.Items.Item("3").Specific;
            double quantity;

            if (mtx_RowsFromDocs != null)
                for (int i = 1; i <= mtx_RowsFromDocs.RowCount; i++)
                {
                    quantity = double.Parse(((SAPbouiCOM.EditText)mtx_RowsFromDocs.Columns.Item("17").Cells.Item(i).Specific).Value);
                    if (quantity > 0)
                    {
                        return true;
                    }
                }

            return false;
        }

        private BatchModel CreateItemModel(Matrix mtx_RowsFromDocs, List<BatchModel> batchModels, int i)
        {
            BatchModel itemModel = new BatchModel();
            itemModel.ItemCode = ((SAPbouiCOM.EditText)mtx_RowsFromDocs.Columns.Item("1").Cells.Item(i).Specific).Value;

            itemModel.CountByItem = batchModels.Count(b => b.ItemCode.Equals(itemModel.ItemCode)) + 1;

            itemModel.TotalNeed = double.Parse(((SAPbouiCOM.EditText)mtx_RowsFromDocs.Columns.Item("17").Cells.Item(i).Specific).Value);

            itemModel.Batch = string.Format("{0}.{1}.{2}", PostingDate.ToString("yyMMdd"), itemModel.BatchAttr1, PostingNo);

            batchModels.Add(itemModel);
            return itemModel;
        }
    }
}
