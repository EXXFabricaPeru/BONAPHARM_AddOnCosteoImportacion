using EXX_BPH_CosteoImportacion.Common.Utiles;
using EXX_Metadata.BL;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Reflection;

namespace EXX_BPH_CosteoImportacion.Presentation
{
    class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                Application oApp = null;
                if (args.Length < 1)
                {
                    oApp = new Application();
                }
                else
                {
                    //If you want to use an add-on identifier for the development license, you can specify an add-on identifier string as the second parameter.
                    //oApp = new Application(args[0], "XXXXX");
                    oApp = new Application(args[0]);
                }
                Global.SBOCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
                if (MDResources.loadMetaData(Assembly.GetExecutingAssembly().GetName().Version, Application.SBO_Application, "EXX", "COSIMP"))
                {
                    var utblMD = (SAPbobsCOM.UserTablesMD)Global.SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
                
                    if (utblMD.GetByKey("EXD_OCIP_CONF"))
                    {
                        //utblMD.Update();
                        var lstOpciones = new List<dynamic>
                            {
                                new { Code = "A001",Name="Código almacén importación",Valor="" },
                                new { Code = "A002",Name="Aumentar cuenta de mayor",Valor="" },
                                new { Code = "A003",Name="Disminuir cuenta de mayor",Valor="" },
                                new { Code = "A004",Name="Cuenta de contrapartida asiento",Valor="" },
                            };
                        //Establezco opciones por defecto
                        var tblConfPM = Global.SBOCompany.UserTables.Item("EXD_OCIP_CONF");
                        foreach (var item in lstOpciones)
                        {
                            if (!tblConfPM.GetByKey(item.Code))
                            {
                                tblConfPM.Code = item.Code;
                                tblConfPM.Name = item.Name;
                                tblConfPM.UserFields.Fields.Item("U_VALOR").Value = item.Valor;
                                tblConfPM.Add();
                            }
                        }
                    }

                    Menu MyMenu = new Menu();
                    MyMenu.AddMenuItems();
                    oApp.RegisterMenuEventHandler(MyMenu.SBO_Application_MenuEvent);
                    Application.SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);
                    oApp.Run();
                }
                else
                {
                    System.Windows.Forms.Application.Exit();
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show(ex.Message);
            }
        }

        static void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            switch (EventType)
            {
                case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_FontChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged:
                case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                    //Exit Add-On
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }
    }
}
