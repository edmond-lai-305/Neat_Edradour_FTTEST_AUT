using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.SDriver;
using NEAT_HARRIS_AUDIO.UDFs;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using static NEAT_HARRIS_AUDIO.FormMain;
using Excel = Microsoft.Office.Interop.Excel;


namespace NEAT_HARRIS_AUDIO.TestProcess.FRQ_MIC_AUT
{
    class Edradour { }
}

namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
        void Edradour_SetBurnInOff()//@@@###
        {
            string ack;
            //set
            SetMsg("Edradour_SetBurnInOff", UDF.COLOR.WORK);
            RunAdbCmd("adb shell am startservice -n com.amtran.factory/.FactoryService --es Action SetBurningMode --ez setMode 0", out ack);

            RunAdbCmd("adb pull /sdcard/Download/command_ack.txt", out ack);
            Thread.Sleep(1000);
            ////get
            //SetMsg("GetBurningMode", UDF.COLOR.WORK);
            //RunAdbCmd("adb shell am startservice -n com.amtran.factory/.FactoryService --es Action GetBurningModeadb pull /sdcard/Download/data_command_ack.txt", out ack);
            //savelogs("GetBurningMode = " + ack);
            //if (ack.Contains("BurningMode") && ack.Contains("0"))
            //{
            //    SetMsg("BurningMode PASS", UDF.COLOR.WORK);
            //    return true;
            //}
            //else
            //{
            //    SetMsg("BurningMode FAIL", UDF.COLOR.FAIL);
            //    return false;
            //}



        }
        bool AP_AUTO_TEST_HARRIS()
        {
            iRetryTime = 0;
            int retrytime = 0;
          
            string strTEXT = "";
            bool SendReturnKey = false;
            int TextLen = 100;
            Byte[] byt = new Byte[TextLen];
            /*
            if (!Directory.Exists(@"D:\\logs\Harris\"))
            {
                Directory.CreateDirectory(@"D:\\logs\Harris\");
            }*/
            if (!Directory.Exists(@"D:\Harris Ap test\result\"))
            {
                Directory.CreateDirectory(@"D:\Harris Ap test\result\");
            }


        reopen:
            System.Threading.Thread.Sleep(5);
            string sn = textBoxSn.Text;
            g_bIO_Singal = false;
            textResult.Text = "";
            //===========
            //string passFile = @"D:\Dixie AV bar test\result\pass.txt";
            string passFile = @"D:\Harris Ap test\result\pass.txt";

            if (System.IO.File.Exists(passFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(passFile);//删除文件
            }
            //----------
            //string failFile = @"D:\Dixie AV bar test\result\fail.txt";
            string failFile = @"D:\Harris Ap test\result\fail.txt";

            if (System.IO.File.Exists(failFile) == true)//查看文件是否存在INS_MES_STATION
            {
                System.IO.File.Delete(failFile);//删除文件
            }
            //===========
#if false
            //AV sound bar SN
            //string xlsFile = @"D:\Dixie_AV_Bar_AP_Data\" + SDriverX.g_modelInfo.sSn + ".xlsx";
            string xlsFile = @"D:\Harris_AP_Data\" + SDriverX.g_modelInfo.sSn + ".xlsx";

            if (System.IO.File.Exists(xlsFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(xlsFile);//删除文件
            }
#endif

            savelogs("[Test item name] : CHECK AP SN LABEL INPUT....");

            //==== ap ui
            string lpClassName = ReadIniFile("TEST", "ClassName", GlobalConfig.sIniPath);
            //lpClassName = "WindowsForms10.Window.8.app.0.213697a_r8_ad1";
            //string lpWindowName = "WindowsForms10.Window.8.app.0.33c0d9d";
            string lpWindowName = ReadIniFile("TEST", "WindowName", GlobalConfig.sIniPath);
            //lpWindowName = "AP_WindowName = Harris_MP.approjx - APx500 v6.1.2(APx585 Demo Mode)";
            string result = "PASS";
            savelogs("lpClassName = " + lpClassName);
            savelogs("lpWindowName = " + lpWindowName);
            g_pMainHwnd = FindWindow(lpWindowName, lpClassName);


            if (g_pMainHwnd == 0)
            {

                //pMainHwnd = FindWindow(lpWindowName, lpClassName);
                //if (pMainHwnd == 0)
                //{
                SetMsg("[A20N2] AP程式未打开或未显示对话框状态，请确认", UDFs.UDF.COLOR.FAIL);
                return false;
                //}
            }
            //==== AP程式对话框
            int hWndX2 = 0;
            string lpWindowName2 = ReadIniFile("TEST", "dhk_WindowName", GlobalConfig.sIniPath);
            if (lpWindowName2 == "")
            {
                //hWndX2 = FindControl(g_pMainHwnd, "WindowsForms10.EDIT.app.0.13965fa_r9_ad1", 1);
                hWndX2 = FindControl(g_pMainHwnd, "WindowsForms10.EDIT.app.0.213697a_r6_ad1", 1);

            }
            else
            {
                hWndX2 = FindControl(g_pMainHwnd, lpWindowName2, 1);
            }
            if (hWndX2 == 0)
            {
                SetMsg("[A20N2] AP程式对话框未显示，请点击", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            savelogs("lpWindowName2 "+lpWindowName2.ToString());
            savelogs("hWndX2 "+hWndX2.ToString());
            savelogs("发送sn到AP对话框"); 
            savelogs("sn = " + sn);
            //发送sn到AP对话框
            //SetControlTextForInput(hWndX2, sn, SendReturnKey);
            SetControlTextForInput(hWndX2, sn, true);
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(100);

            //SendMessage((IntPtr)hWndX2, VM_KEYDOWN, VK_RETURN, 0);
            //==== AP ok_WindowName
            int hWndX4 = 0;
            string lpWindowName3 = ReadIniFile("TEST", "ok_WindowName", GlobalConfig.sIniPath);
            savelogs("BUTTON ");
            lpWindowName3 = "WindowsForms10.BUTTON.app.0.213697a_r6_ad1";
                hWndX4 = FindControl(g_pMainHwnd, lpWindowName3, 2);
            savelogs("lpWindowName3 = " + lpWindowName3);

            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(1000);
            /*
            if (lpWindowName3 == "")
            {
                // hWndX4 = FindControl(g_pMainHwnd, "WindowsForms10.BUTTON.app.0.13965fa_r9_ad1", 2);
                hWndX4 = FindControl(g_pMainHwnd, "WindowsForms10.BUTTON.app.0.213697a_r8_ad1", 2);
            }
            else
            {
                hWndX4 = FindControl(g_pMainHwnd, lpWindowName3, 2);
            }*/

            //WindowsForms10.EDIT.app.0.13965fa_r9_ad1
            /*
            if (hWndX4 == 0)
            {
                SetMsg("[A20N2] AP程式对话框OK按钮未显示，请点击", UDFs.UDF.COLOR.FAIL);
                return false;//@@@
            }
            else
            {
                System.Threading.Thread.Sleep(500);
                ControlClick(hWndX4);
                //SendMessage(IntPtr hWnd, int Msg, IntPtr wParam, string lParam);
                //SendMessage((IntPtr)hWndX2, VM_KEYDOWN, VK_RETURN, 0);
                ControlClick(hWndX4);
                System.Threading.Thread.Sleep(1000);
                savelogs("ControlClick");

            }
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(100);*/

            savelogs("[Test item name] : CHECK AP SN LABEL INPUT..../PASS");


            SetMsg("AP START.....", UDFs.UDF.COLOR.WORK2);
            savelogs("[Test item name] : AP AUTO TEST START..... ");
            //WindowsForms10.msctls_progress32.app.0.33c0d9d  1 进度条
            // WindowsForms10.Window.8.app.0.33c0d9d  4   调整提示符
            // WindowsForms10.STATIC.app.0.33c0d9d  1   DONE/Fail

            Int32 test_times = 0;
            do
            {
                strTEXT = "";

                retrytime++;
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(1000);

                //lpClassName = "Sequence";
                //lpWindowName = "WindowsForms10.Window.8.app.0.13965fa_r9_ad1";
                lpClassName = ReadIniFile("TEST", "Sequence_ClassName", GlobalConfig.sIniPath);
                //lpClassName = "Sequence";
                savelogs("Sequence_ClassName");
                savelogs("lpClassName = " + lpClassName);
                savelogs("lpWindowName = " + lpWindowName);
                g_pMainHwnd2 = FindWindow(lpWindowName, lpClassName);
                System.Windows.Forms.Application.DoEvents();
                if (g_pMainHwnd2 != 0)
                {
                    lpWindowName = ReadIniFile("TEST", "Sequence_WindowName", GlobalConfig.sIniPath);
                    //lpWindowName = "WindowsForms10.STATIC.app.0.213697a_r8_ad1";
                    savelogs("Sequence_WindowName");
                    //savelogs("lpClassName = " + lpClassName);
                    savelogs("lpWindowName = " + lpWindowName);
                    int hWndX3 = FindControl(g_pMainHwnd2, lpWindowName, 1);
                    SendMessage((IntPtr)hWndX3, WM_GETTEXT, TextLen + 1, byt);
                   // SendMessage((IntPtr)hWndX3, LB_GETTEXT, TextLen + 1, byt);
                    
                    string str = Encoding.Default.GetString(byt).Replace("\0", "");
                    strTEXT = str;
                    System.Threading.Thread.Sleep(50);
                    System.Windows.Forms.Application.DoEvents();
                }
           
               // ===========
                
                if (System.IO.File.Exists(passFile) == true)//查看文件是否存在
                {
                    strTEXT = "Passed";
                    textResult.Text = "PASS";
                    //AP_strTEXT = "PASS";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(1000);
              
                }
                /*
                if (System.IO.File.Exists(failFile) == true)//查看文件是否存在
                {
                    textResult.Text = "FAIL";
                    //AP_strTEXT = "PASS";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    SetMsg("[A21N4] AP TEST FAIL", UDFs.UDF.COLOR.FAIL);
                    return false;
                }*/

               // ===========
                if (strTEXT.Contains("Passed")  || strTEXT.Contains("DonesStrip1") )
                {

                    textResult.Text = "PASS";
                    strTEXT = "PASS";
                    savelogs("APx500 Passed");
                }
                else if (strTEXT == "Failed")
                {
                    textResult.Text = "FAIL";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(6000);
                    /*(no use)
                    if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        return false;
                    }*/
                    SetMsg("[A20N3] ap test fail", UDFs.UDF.COLOR.FAIL);
                    return false;

                }
                else if (ResultCheck(strTEXT, "Failed") == true)
                {
                    textResult.Text = "FAIL";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    /*(no use)
                    if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                        return false;
                    }*/
                    SetMsg("[A20N3] ap test fail", UDFs.UDF.COLOR.FAIL);
                    return false;

                }
                else if (g_bIO_Singal == true)
                {
                    SetMsg("[A20N3] test stop", UDFs.UDF.COLOR.FAIL);
                    return false;
                }
                else
                {
                   // savelogs("strTEXT = "+ strTEXT);
                    //int hWndX6 = FindControl(g_pMainHwnd, "WindowsForms10.Window.8.app.0.33c0d9d", 4);
                    //System.Threading.Thread.Sleep(50);
                    //SendMessage((IntPtr)hWndX6, WM_GETTEXT, TextLen + 1, byt);
                    //string str2 = Encoding.Default.GetString(byt).Replace("\0", "");
                    ////strTEXT = str;
                    //textBoxAck.AppendText(str2.Replace("\0", "").Replace("\u0001", "").Replace("\u0002", "") + "\r\n");
                }



               /*
                string sourceXlsx = @"D:\Harris Ap test\result\pass.txt";

                if (System.IO.File.Exists(sourceXlsx) == true)//查看文件是否存在
                {
                    textResult.Text = "PASS";
                    strTEXT = "PASS";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(6000);
                }*/

                test_times++;
                if (strTEXT == "PASS" || strTEXT == "DonesStrip1")
                {
                    System.Windows.Forms.Application.DoEvents();
                    SetMsg("ap auto test pass ...", UDFs.UDF.COLOR.PASS);
                    savelogs("ap auto test times = " + test_times);
                }
                else
                {
                    //show listbox but no record 
                    SetMsgCntA1T5App("ap auto test ..." + test_times, UDFs.UDF.COLOR.WORK);
                    // SetMsg("ap auto test ..." + test_times, UDFs.UDF.COLOR.WORK);

                    //if (test_times > 340)
                    //if (test_times > 420)
                    //if (test_times > 240)
                    if (test_times > 80)
                    {
                        string msgg = "[A20N15]ap auto test timeout over 240 sec";
                        SetMsg("[A20N15]ap auto test timeout over 240 sec" + test_times, UDFs.UDF.COLOR.FAIL);
                        savelogs("ap auto test times = " + test_times);
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        //return false;
                        boolValue = false;
                        break;
                    }
                }
                this.TopMost = true;
            }
            while (strTEXT != result);


            savelogs("[Test item name] : AP AUTO TEST START..... /PASS");



            if (boolValue == false)
            {
                return false;
            }

            return true;
        }
    }
}
