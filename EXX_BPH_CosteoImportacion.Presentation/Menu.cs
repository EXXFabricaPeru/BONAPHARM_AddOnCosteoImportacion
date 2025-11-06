using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace EXX_BPH_CosteoImportacion.Presentation
{
    class Menu
    {
        public void AddMenuItems()
        {
            try
            {
                Application.SBO_Application.StatusBar.SetText("EXX CIP: cargando addon", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

                Application.SBO_Application.Forms.GetForm("169", 1)?.Freeze(true);

            }
            catch (Exception er)
            { //  Menu already exists
                Application.SBO_Application.SetStatusBarMessage(er.Message, SAPbouiCOM.BoMessageTime.bmt_Short, true);
            }
            finally
            {
                Application.SBO_Application.Forms.GetForm("169", 1)?.Freeze(false);
                Application.SBO_Application.Forms.GetForm("169", 1)?.Update();
                Application.SBO_Application.StatusBar.SetText("EXX CIP: addon de costos de importación cargado correctamente", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
            }
        }

        public void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal.BeforeAction && pVal.MenuUID == "EXX_BPH_CosteoImportacion.Presentation.Form1")
                {
                    /*
                    Form1 activeForm = new Form1();
                    activeForm.Show();
                    */
                }

                if (pVal.BeforeAction && (pVal.MenuUID == "1282" || pVal.MenuUID == "1287"))
                {
                    var activeForm = Application.SBO_Application.Forms.ActiveForm;

                    if (activeForm != null & activeForm.TypeEx == "940")
                    {
                        try
                        {
                            Task.Factory.StartNew(() =>
                            {
                                Thread.Sleep(250);
                                activeForm.Items.Item("btnCstImp").Enabled = false;
                            });
                        }
                        catch (Exception ex) { }
                    }
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox(ex.ToString(), 1, "Ok", "", "");
            }
        }

    }
}
