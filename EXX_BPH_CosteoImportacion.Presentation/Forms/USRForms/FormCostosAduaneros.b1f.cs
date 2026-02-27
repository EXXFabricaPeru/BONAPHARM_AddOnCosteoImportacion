using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using static EXX_BPH_CosteoImportacion.Common.Utiles.Global;

namespace EXX_BPH_CosteoImportacion.Presentation.Forms.USRForms
{
    [FormAttribute("FormCostosAduaneros", "Forms/USRForms/FormCostosAduaneros.b1f")]
    class FormCostosAduaneros : UserFormBase
    {
        private SAPbouiCOM.StaticText StaticText0;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.StaticText StaticText2;
        private SAPbouiCOM.EditText EditText2;
        private SAPbouiCOM.StaticText StaticText3;
        private SAPbouiCOM.StaticText StaticText4;
        private SAPbouiCOM.EditText EditText3;
        private SAPbouiCOM.EditText EditText4;
        private SAPbouiCOM.LinkedButton LinkedButton0;
        private SAPbouiCOM.LinkedButton LinkedButton1;
        private SAPbouiCOM.StaticText StaticText5;
        private SAPbouiCOM.StaticText StaticText6;
        private SAPbouiCOM.EditText EditText5;
        private SAPbouiCOM.EditText EditText6;
        private SAPbouiCOM.Matrix mtxPreciosEntrega;
        private SAPbouiCOM.EditText EditText7;
        private SAPbouiCOM.StaticText StaticText7;
        private SAPbouiCOM.StaticText StaticText8;
        private SAPbouiCOM.EditText EditText8;
        private SAPbouiCOM.EditText EditText9;

        private int _idTransfStock = 0;

        private SAPbouiCOM.DBDataSource dbsEXD_OCIP;
        private SAPbouiCOM.DBDataSource dbsEXD_CIP1;

        public FormCostosAduaneros(int idTransfStock)
        {
            this._idTransfStock = idTransfStock;
            MostrarDatosPorEstado();
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.mtxPreciosEntrega = ((SAPbouiCOM.Matrix)(this.GetItem("Item_0").Specific));
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_1").Specific));
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_2").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("Item_3").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Button0.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.Button0_PressedAfter);
            this.Button0.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Button0_PressedBefore);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_4").Specific));
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("Item_5").Specific));
            this.StaticText2 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_6").Specific));
            this.EditText2 = ((SAPbouiCOM.EditText)(this.GetItem("Item_7").Specific));
            this.StaticText3 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_8").Specific));
            this.StaticText4 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_9").Specific));
            this.EditText3 = ((SAPbouiCOM.EditText)(this.GetItem("Item_10").Specific));
            this.EditText4 = ((SAPbouiCOM.EditText)(this.GetItem("Item_11").Specific));
            this.LinkedButton0 = ((SAPbouiCOM.LinkedButton)(this.GetItem("Item_12").Specific));
            this.LinkedButton1 = ((SAPbouiCOM.LinkedButton)(this.GetItem("Item_13").Specific));
            this.StaticText5 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_14").Specific));
            this.StaticText6 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_15").Specific));
            this.EditText5 = ((SAPbouiCOM.EditText)(this.GetItem("Item_16").Specific));
            this.EditText6 = ((SAPbouiCOM.EditText)(this.GetItem("Item_17").Specific));
            this.EditText7 = ((SAPbouiCOM.EditText)(this.GetItem("Item_18").Specific));
            this.dbsEXD_OCIP = this.UIAPIRawForm.DataSources.DBDataSources.Item("@EXD_OCIP");
            this.dbsEXD_CIP1 = this.UIAPIRawForm.DataSources.DBDataSources.Item("@EXD_CIP1");
            this.StaticText7 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_19").Specific));
            this.StaticText8 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_20").Specific));
            this.EditText8 = ((SAPbouiCOM.EditText)(this.GetItem("Item_21").Specific));
            this.EditText9 = ((SAPbouiCOM.EditText)(this.GetItem("Item_22").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private void OnCustomInitialize()
        {
            /*Personalizando matrix*/
            this.mtxPreciosEntrega.Columns.Item("Col_2").ColumnSetting.SumType = SAPbouiCOM.BoColumnSumType.bst_Auto;
            this.mtxPreciosEntrega.Columns.Item("Col_3").Visible = false;
        }

        private void CargarDatosAlFormulario()
        {
            var stockTransfer = (SAPbobsCOM.StockTransfer)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
            var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            var nroFila = 0;

            stockTransfer.GetByKey(_idTransfStock);
            dbsEXD_OCIP.SetValue("U_DOCENTRY_TS", 0, _idTransfStock.ToString());
            dbsEXD_OCIP.SetValue("U_DOCNUM_TS", 0, stockTransfer.DocNum.ToString());
            dbsEXD_OCIP.SetValue("U_FECHA_CONTABILIZACION", 0, stockTransfer.DocDate.ToString("yyyyMMdd"));
            dbsEXD_OCIP.SetValue("U_FECHA_DOCUMENTO", 0, stockTransfer.DocDate.ToString("yyyyMMdd"));
            dbsEXD_OCIP.SetValue("U_COD_ALMACEN_ORG", 0, stockTransfer.FromWarehouse);
            dbsEXD_OCIP.SetValue("U_COD_ALMACEN_DST", 0, stockTransfer.ToWarehouse);
            dbsEXD_OCIP.SetValue("U_NUM_IMPORTACION", 0, ObtenerNumeroDeImportacion());

            dbsEXD_CIP1.Clear();
            recSet.DoQuery("select * from OALC");
            while (!recSet.EoF)
            {
                dbsEXD_CIP1.InsertRecord(nroFila);
                dbsEXD_CIP1.Offset = nroFila;
                dbsEXD_CIP1.SetValue("U_COD_PRECENT", nroFila, recSet.Fields.Item("AlcCode").Value.ToString());
                dbsEXD_CIP1.SetValue("U_DSC_PRECENT", nroFila, recSet.Fields.Item("AlcName").Value.ToString());
                dbsEXD_CIP1.SetValue("U_COD_CUENTA", nroFila, recSet.Fields.Item("LaCAllcAcc").Value.ToString());
                recSet.MoveNext();
                nroFila++;
            }
            mtxPreciosEntrega.LoadFromDataSource();
        }

        private void Button0_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            var totalCostoImp = this.mtxPreciosEntrega.Columns.Item("Col_2").ColumnSetting.SumValue;
            totalCostoImp = string.IsNullOrWhiteSpace(totalCostoImp) ? "0.00" : totalCostoImp;
            var impCostImp = double.Parse(totalCostoImp, System.Globalization.CultureInfo.InvariantCulture);
            if (impCostImp <= 0)
            {
                Application.SBO_Application.StatusBar.SetText("Debe registrar un importe de costos de importación valido", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                BubbleEvent = false;
                return;
            }

            try
            {
                CrearRevalorizacion_Asiento(impCostImp);
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                BubbleEvent = false;
            }
        }

        private void CrearRevalorizacion_Asiento(double impCostImp)
        {
            var matRev = (SAPbobsCOM.MaterialRevaluation)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oMaterialRevaluation);
            var asiento = (SAPbobsCOM.JournalEntries)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oJournalEntries);
            var stockTransfer = (SAPbobsCOM.StockTransfer)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
            var tblConf = SBOCompany.UserTables.Item("EXD_OCIP_CONF");
            var rslt = 0;
            var nroLineaAS = 0;
            var ctaIncremento = string.Empty;
            var ctaDisminucion = string.Empty;
            var ctaContrapartida = string.Empty;
            //var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            //var nroFila = 0;

            //Cuenta de aumento
            tblConf.GetByKey("A002");
            ctaIncremento = tblConf.UserFields.Fields.Item("U_VALOR").Value.ToString();

            if (string.IsNullOrWhiteSpace(ctaIncremento)) throw new Exception("No se ha registrado el número de la cuenta de incremento");

            //Cuenta de disminucion
            tblConf.GetByKey("A003");
            ctaDisminucion = tblConf.UserFields.Fields.Item("U_VALOR").Value.ToString();
            if (string.IsNullOrWhiteSpace(ctaDisminucion)) throw new Exception("No se ha registrado el número de la cuenta de disminución");

            //Cuenta de aumento
            tblConf.GetByKey("A004");
            ctaContrapartida = tblConf.UserFields.Fields.Item("U_VALOR").Value.ToString();
            if (string.IsNullOrWhiteSpace(ctaContrapartida)) throw new Exception("No se ha registrado el número de la cuenta de contrapartida");

            stockTransfer.GetByKey(_idTransfStock);
            try
            {
                SBOCompany.StartTransaction();

                matRev.RevalType = "P";
                matRev.DocDate = DateTime.ParseExact(dbsEXD_OCIP.GetValue("U_FECHA_CONTABILIZACION", 0), "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture);
                matRev.TaxDate = DateTime.ParseExact(dbsEXD_OCIP.GetValue("U_FECHA_DOCUMENTO", 0), "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture);

                for (int i = 0; i < stockTransfer.Lines.Count; i++)
                {
                    stockTransfer.Lines.SetCurrentLine(i);
                    matRev.Lines.SetCurrentLine(i);
                    matRev.Lines.ItemCode = stockTransfer.Lines.ItemCode;
                    matRev.Lines.WarehouseCode = stockTransfer.Lines.WarehouseCode;
                    matRev.Lines.RevaluationIncrementAccount = ObtenerCodigoSAPCuenta(ctaIncremento);
                    matRev.Lines.RevaluationDecrementAccount = ObtenerCodigoSAPCuenta(ctaDisminucion);
                    matRev.Lines.Price = impCostImp;
                    matRev.Lines.Add();
                }

                rslt = matRev.Add();

                if (rslt != 0)
                {
                    if (SBOCompany.InTransaction) SBOCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                    throw new Exception(SBOCompany.GetLastErrorDescription());
                }
                dbsEXD_OCIP.SetValue("U_ID_REVALORIZACION", 0, SBOCompany.GetNewObjectKey());

                asiento.TaxDate = matRev.TaxDate;
                asiento.VatDate = matRev.DocDate;
                asiento.DueDate = matRev.TaxDate;
                asiento.Memo = dbsEXD_OCIP.GetValue("U_NUM_IMPORTACION", 0);

                asiento.Lines.SetCurrentLine(nroLineaAS);
                asiento.Lines.AccountCode = ObtenerCodigoSAPCuenta(ctaContrapartida);
                asiento.Lines.Credit = impCostImp;

                mtxPreciosEntrega.FlushToDataSource();
                var impDeb = 0.00;
                for (int i = 0; i < dbsEXD_CIP1.Size; i++)
                {
                    dbsEXD_CIP1.Offset = i;
                    impDeb = double.Parse(dbsEXD_CIP1.GetValue("U_IMPORTE", i), System.Globalization.CultureInfo.InvariantCulture);
                    if (impDeb <= 0) continue;
                    asiento.Lines.Add();
                    asiento.Lines.SetCurrentLine(++nroLineaAS);
                    asiento.Lines.AccountCode = dbsEXD_CIP1.GetValue("U_COD_CUENTA", i);
                    asiento.Lines.Debit = impDeb;
                }

                rslt = asiento.Add();

                if (rslt != 0)
                {
                    if (SBOCompany.InTransaction) SBOCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                    throw new Exception(SBOCompany.GetLastErrorDescription());
                }
                if (SBOCompany.InTransaction) SBOCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                dbsEXD_OCIP.SetValue("U_ID_ASIENTO", 0, SBOCompany.GetNewObjectKey());
                dbsEXD_OCIP.SetValue("Status", 0, "C");
            }
            catch
            {
                if (SBOCompany.InTransaction) SBOCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                dbsEXD_OCIP.SetValue("U_ID_REVALORIZACION", 0, null);
                throw;
            }
        }

        private string ObtenerCodigoSAPCuenta(string nroCuenta)
        {
            var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            var sqlQry = $"select \"AcctCode\" from OACT where \"FormatCode\" = '{nroCuenta}'";

            recSet.DoQuery(sqlQry);

            if (recSet.EoF)
            {
                throw new Exception($"No se obtuvieron resultados al consultar el código de la cuenta:{nroCuenta}");
            }
            return recSet.Fields.Item(0).Value.ToString();
        }


        private void MostrarDatosPorEstado()
        {
            var sqlQry = $"select \"DocEntry\" from \"@EXD_OCIP\" where U_DOCENTRY_TS = '{_idTransfStock}'";
            var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            recSet.DoQuery(sqlQry);
            if (recSet.EoF)
            {
                this.CargarDatosAlFormulario();
            }
            else
            {
                var cnds = (SAPbouiCOM.Conditions)Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_Conditions);
                var cnd = cnds.Add();
                cnd.Alias = "DocEntry";
                cnd.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                cnd.CondVal = recSet.Fields.Item(0).Value.ToString();

                dbsEXD_OCIP.Query(cnds);
                dbsEXD_CIP1.Query(cnds);
                mtxPreciosEntrega.LoadFromDataSource();

                mtxPreciosEntrega.Columns.Item("Col_2").Cells.Item(1).Click(SAPbouiCOM.BoCellClickType.ct_Regular);
                EditText7.Item.Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                this.UIAPIRawForm.Mode = SAPbouiCOM.BoFormMode.fm_VIEW_MODE;
            }
        }

        private void Button0_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            MostrarDatosPorEstado();
        }

        private string ObtenerNumeroDeImportacion()
        {
            var recSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            var sqlQry = "select 'IM' + right('000000'+ ltrim(coalesce(max(DocEntry),0)+ 1),6) as \"NROIMP\" from \"@EXD_OCIP\"";

            recSet.DoQuery(sqlQry);

            return recSet.Fields.Item(0).Value.ToString();
        }
    }
}
