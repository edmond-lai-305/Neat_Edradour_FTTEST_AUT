using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.IO;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Windows.Forms;
using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.SDriver;
namespace NEAT_HARRIS_AUDIO.TestProcess.FUD
{
    class Cardhu{}
}


namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
        bool FUD_Cardhu()
        {
            serialPort.Write("su" + "\r");
            Delay(1000);
            serialPort.Write("echo 1 > /sys/devices/soc/c17a000.i2c/i2c-6/6-002d/flex" + "\r");
            Delay(3000);
            if (CheckUpgradeToolsVersion_Cardhu() == false) return false;
            if (Cardhu_UpgradeFW_Batch() == false) return false;
            if (Cardhu_UpgradeFW() == false) return false;

            return true;
        }
        bool CheckUpgradeToolsVersion_Cardhu()
        {
            string text;
            string fudfw = "";
            string strBuf = "";
            try
            {
                strBuf = ReadIniFile("TEST", "Cmd3Path", GlobalConfig.sIniPath);
                if (strBuf.Length != 0)
                {
                    GlobalConfig.sCmd3Path = strBuf.Trim();
                }
            }
            catch (Exception ex)
            {
                SetMsg("00路径fail", UDFs.UDF.COLOR.FAIL);
                MessageBox.Show(ex.Message);
            }
           
            SetMsg("Read user FW ver...", UDFs.UDF.COLOR.WORK);
            try
            {
                text = File.ReadAllText(GlobalConfig.sCmd3Path + "\\" + "version.txt");
                SetMsg("v:"+text, UDFs.UDF.COLOR.WORK);
            }
            catch (Exception ex)
            {
                SetMsg("Read user FW ver Fail:" + ex.Message, UDFs.UDF.COLOR.FAIL);
                return false;
            }
            string FLAG = wbc.iniFile.GetPrivateStringValue("FW_USER_all", "flag", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
            if (FLAG == "1")
            {
                fudfw = wbc.iniFile.GetPrivateStringValue("FW_USER_all", "FW", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                // FLAG = wbc.iniFile.GetPrivateStringValue("FW_USER", "flag", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                if (fudfw != "" && fudfw != "0")
                {
                    g_sCardFUDVer = fudfw;
                    SetMsg("服务器路径1" + "\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini", UDFs.UDF.COLOR.WORK);
                    SetMsg("服务器分位" + fudfw, UDFs.UDF.COLOR.WORK);
                }
               
            }
            FLAG = wbc.iniFile.GetPrivateStringValue("FW_USER", "flag", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
            if (FLAG == "1")
            {
                fudfw = wbc.iniFile.GetPrivateStringValue("FW_USER", textBoxPn.Text, @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                //CHECK VER
                if (fudfw != "" && fudfw != "0")
                {
                    g_sCardFUDVer = fudfw;
                    SetMsg("服务器路径1" + "\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini", UDFs.UDF.COLOR.WORK);
                    SetMsg("服务器pn分位" + fudfw, UDFs.UDF.COLOR.WORK);
                }
                else
                {
                    SetMsg("读取服务器pn分位:" + fudfw, UDFs.UDF.COLOR.WORK);
                }
            }
            
            FLAG = wbc.iniFile.GetPrivateStringValue("FW_SO", "flag", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
            if (FLAG == "1")
            {
                fudfw = wbc.iniFile.GetPrivateStringValue("FW_SO", SDriverX.g_modelInfo.sWord, @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                // FLAG = wbc.iniFile.GetPrivateStringValue("FW_USER", "flag", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                if (fudfw != "" && fudfw != "0")
                {
                    g_sCardFUDVer = fudfw;
                    strBuf = ReadIniFile("TEST", "soPath", Application.StartupPath + "\\PRETEST.ini");
                    if (strBuf.Length != 0)
                    {
                        GlobalConfig.sCmd3Path = strBuf.Trim();
                        try
                        {
                            text = File.ReadAllText(GlobalConfig.sCmd3Path + "\\" + "version.txt");
                            SetMsg("Read soFW ver:" + text, UDFs.UDF.COLOR.WORK);
                        }
                        catch (Exception ex)
                        {
                            SetMsg("Read user FW ver Fail:" + ex.Message, UDFs.UDF.COLOR.FAIL);
                            return false;
                        }
                        //flag = true;
                    }
                    SetMsg("读取服务器路径1" + "\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini", UDFs.UDF.COLOR.WORK);
                    SetMsg("读取服务器分位so:" + fudfw, UDFs.UDF.COLOR.WORK);
                }
                else 
                {
                    SetMsg("读取服务器分位so:" + fudfw, UDFs.UDF.COLOR.WORK);
                }
            }
            if (ResultCheck(text, g_sCardFUDVer) == false) 
            {
                //SetMsg(string.Format("警告：FW版本错误，请向PE、TE核实。'{0}'<>'{1}'", text, g_sBarraFUDVer), UDFs.UDF.COLOR.FAIL);
                SetMsg("警告：FW版本错误，请向PE、TE核实。", UDFs.UDF.COLOR.FAIL);
                System.Diagnostics.Process.Start("notepad.exe", @"\\192.168.158.25\\te\\setup\\FTTEST\\FWVISON\\FW.ini");
                System.Diagnostics.Process.Start("notepad.exe", GlobalConfig.sCmd3Path + "\\" + "version.txt");
                return false;
            }
            FW_TEMP = text;
            return true;
        }

        bool Cardhu_UpgradeFW()
        {
            string ack = string.Empty;
            int nRetryTime = 0;

            SetMsg("FW烧录即将开始...", UDFs.UDF.COLOR.WORK);
            SetMsg("烧录自动进行，请勿手动操作，以免错误", UDFs.UDF.COLOR.WARN);
            SetMsg("烧录时间过长，请耐心等候", UDFs.UDF.COLOR.WARN);

            Process process = new Process();
            process.StartInfo.FileName = "cmd";
            process.StartInfo.Arguments = " /c " + GlobalConfig.sCmd3Path + "\\" + "AndroidFlash.bat"; // " /c adb shell cat /sdcard/Download/command_ack.txt"
            process.StartInfo.UseShellExecute = true;
            process.StartInfo.WindowStyle = ProcessWindowStyle.Minimized;
            process.StartInfo.CreateNoWindow = false;
            process.Start();
            nRetryTime = 0;
            do
            {
                nRetryTime++;
                if (nRetryTime > 240)
                {
                    SetMsg("FW烧录失败，操作超时", UDFs.UDF.COLOR.FAIL);
                    KillFudAllProcess();
                    return false;
                }
                Delay(1000);
            } while (process.HasExited == false);

            if (process.ExitCode != 0xff00)
            {
                SetMsg("退出代码错误," + process.ExitCode.ToString(), UDFs.UDF.COLOR.FAIL);
                return false;
            }

            SetMsg("烧录完成", UDFs.UDF.COLOR.WORK);

            return true;
        }
        bool Cardhu_UpgradeFW_Batch()
        {
            if (File.Exists(Application.StartupPath + @"\cardhu_fud.bat"))
            {
                string ack = string.Empty;
                SetMsg("Run cardhu default cmd...", UDFs.UDF.COLOR.WORK);
                RunAdbCmd(Application.StartupPath + @"\cardhu_fud.bat", out ack);
            }
            return true;
        }
    }
}