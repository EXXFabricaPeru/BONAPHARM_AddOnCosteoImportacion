using EXX_BPH_CosteoImportacion.Presentation.Forms.USRForms;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static EXX_BPH_CosteoImportacion.Common.Utiles.Global;

namespace EXX_BPH_CosteoImportacion.Presentation.Forms.SBOForms
{
    [FormAttribute("940")]
    public class StockTransfer : SystemFormBase
    {

        private SAPbouiCOM.Button btnAdd = null;
        private SAPbouiCOM.Matrix mtxDetalle = null;

        public override void OnInitializeComponent()
        {
            base.OnInitializeComponent();
            GenerateUserControls();

            btnAdd = (SAPbouiCOM.Button)this.GetItem("1").Specific;
            btnAdd.PressedBefore += BtnAdd_PressedBefore;

            mtxDetalle = (SAPbouiCOM.Matrix)GetItem("23").Specific;
        }

        private void BtnAdd_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            //Validar que no haya stock en almacén de importacion

            //BubbleEvent = !ExisteItemEnAlmacenImportacion();
        }

        private void GenerateUserControls()
        {
            var item = this.UIAPIRawForm.Items.Add("btnCstImp", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
            item.Left = this.UIAPIRawForm.Items.Item("1250000074").Left - 125;
            item.Top = this.UIAPIRawForm.Items.Item("1250000074").Top;
            item.Width = 120;
            item.LinkTo = "1250000074";
            item.Enabled = false;

            var btnCostosImportacion = (SAPbouiCOM.Button)item.Specific;
            btnCostosImportacion.Caption = "Costos de importación";

            btnCostosImportacion.PressedAfter += BtnCostosImportacion_PressedAfter;
        }

        private void BtnCostosImportacion_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            var idTrnsStock = Convert.ToInt32(this.UIAPIRawForm.DataSources.DBDataSources.Item("OWTR").GetValue("DocEntry", 0));
            new FormCostosAduaneros(idTrnsStock).Show();
        }

        protected override void OnFormDataLoadAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        {
            base.OnFormDataLoadAfter(ref pVal);
        }

        private bool ExisteItemEnAlmacenImportacion()
        {
            var codItem = string.Empty;
            var codAlmacen = string.Empty;
            var tblConf = SBOCompany.UserTables.Item("EXD_OCIP_CONF");
            var sqlQry = "select 'E' from OITW where \"ItemCode\" = '{0}' and \"WhsCode\" = '{1}' and \"OnHand\">0";
            var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            tblConf.GetByKey("A001");
            var codAlmImp = tblConf.UserFields.Fields.Item("U_VALOR").Value.ToString();


            for (int i = 0; i < mtxDetalle.RowCount; i++)
            {
                codItem = ((SAPbouiCOM.EditText)mtxDetalle.GetCellSpecific("1", i + 1)).Value;
                codAlmacen = ((SAPbouiCOM.EditText)mtxDetalle.GetCellSpecific("5", i + 1)).Value;

                if (codAlmacen == codAlmImp)
                {
                    recSet.DoQuery(string.Format(sqlQry,codItem,codAlmacen));
                    if (!recSet.EoF) 
                    {
                        Application.SBO_Application.StatusBar.SetText($"Existe stock para el artículo: {codItem}, en el almacén de importaciones", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        return true;
                    }                      
                }
            }

            return false;
        }

    }
}
