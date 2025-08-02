using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using NEAT_HARRIS_AUDIO.UDFs;
using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.Database;
using NEAT_HARRIS_AUDIO.SDriver;
using System.Data.OleDb;
using System.IO;
using System.Net;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Threading;
using System.Diagnostics;

using Excel = Microsoft.Office.Interop.Excel;

using AvtcExFunc;
using CommonDefine;
using Microsoft.Office.Interop.Excel;
using System.Net.Mail;

using Renci.SshNet;
using static System.Net.WebRequestMethods;
using static System.Net.Mime.MediaTypeNames;
using System.Net.NetworkInformation;
using System.Runtime.InteropServices.ComTypes;

namespace NEAT_HARRIS_AUDIO.TestProcess.PRE
{
    class xm{ }
}

namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
        //private static int g_pTextHwnd = 0;
        [DllImport("User32.dll")]
        public static extern string GetWindowText(int hwnd, string lpClassName, int cch);
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("User32.dll")]
        public static extern int FindWindow(string lpClassName, string lpWindowName);
        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("User32.dll")]
        public static extern IntPtr FindWindowEx(IntPtr hwndParent, IntPtr hwndChildAfter, string lpClassName, string lpWindowName);

        [DllImport("User32.dll")]
        public static extern bool PostMessage(int hWnd, uint msg, uint wParam, uint lParam);

        [DllImport("User32.dll")]
        public static extern bool IsWindow(IntPtr hWnd);

        [DllImport("User32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool RegisterHotKey(IntPtr hWnd, int id, int modifiers, Keys vk);

        [DllImport("user32.dll")]
        private static extern bool UnregisterHotKey(IntPtr hWnd, int id);
        [DllImport("TDXK.DLL")]
        private static extern int FindControl(int hwnd, string className, int index);

        [DllImport("TDXK.DLL")]
        private static extern bool ControlClick(int hwnd);
        [DllImport("TDXK.DLL")]
        private static extern bool SetControlTextForInput(int hwnd, string lpcszText, bool SendReturnKey);

        [DllImport("TDXK.DLL")]
        private static extern string GetControlTextForVB(int hwnd, string className, int index);
        [DllImport("TDXK.DLL")]
        private static extern string GetControlText(int hwnd, string className, int index);

        [DllImport("User32.dll", EntryPoint = "SendMessage")]
        public static extern int SendMessage(IntPtr hWnd, int Msg, IntPtr wParam, string lParam);

        [DllImport("user32.dll")]
        public static extern int SendMessage(IntPtr hwnd, int msg, int p1, int p2);
        [DllImport("user32.dll", EntryPoint = "SendMessageA")]

        public static extern int SendMessage(IntPtr hwnd, int wMsg, int wParam, Byte[] lParam);

        [DllImport("user32.dll")]

        public static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")]
        private static extern void mouse_event(int dwFlags, int dx, int dy, int dwData, int dwExtraInfo);
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr hWnd, UInt32 Msg, int wParam, StringBuilder lParam);
        public const int WM_GETTEXTLENGTH = 0x0E;
        public const int WM_GETTEXT = 0x0D;
        public const int VM_KEYDOWN = 0x100;
        public const int WM_KEYUP = 0x101;
        public const int VM_SYSKEYWOWN = 0x104;
        public const int VK_RETURN = 0xD;
        public const int WM_SETTEXT = 0xC;
        public const int LB_GETCOUNT = 0x018B;
        public const int LB_GETTEXT = 0x0189;

        

        //private const uint WM_KEYDOWN = 0x0100;
        //private const uint WM_KEYUP = 0x0101;

        public const int MOUSEEVENTF_LEFTDOWN = 0x02;
        public const int MOUSEEVENTF_LEFTUP = 0x04;

        // 结构体用于存储窗口坐标
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        // 模拟鼠标点击
        public static void ClickLeftMouse(int x, int y)
        {
            SetCursorPos(x, y);
            Thread.Sleep(100); // Optional delay to visually see the mouse move
            mouse_event(MOUSEEVENTF_LEFTDOWN, x, y, 0, 0);
            mouse_event(MOUSEEVENTF_LEFTUP, x, y, 0, 0);
        }

        public static void SimulateKeyboardInput(string message)
        {
            // 使用 SendKeys 模拟键盘输入
            SendKeys.Send(message);
            SendKeys.Send("{ENTER}");
            Thread.Sleep(100); // 等待一段时间
        }

        public static void EneterKeyboardInput(string message)
        {
            // 使用 SendKeys 模拟键盘输入
            SendKeys.Send("{ENTER}");
            Thread.Sleep(100); // 等待一段时间
        }
        //[DllImport("Kernel32.dll")]
        //private static extern long GetPrivateProfileString(string section, string key,
        //     string def, StringBuilder retVal, int size, string filePath);
        //public static string ReadIniFile(string section, string key, string filePath)
        //{
        //    StringBuilder keyString = new StringBuilder(1024);
        //    string def = null;
        //    GetPrivateProfileString(section, key, def, keyString, 1024, filePath);
        //    return keyString.ToString().Trim();
        //}
        //public static string sinst_mic1 = string.Empty;
        //public static string builddate2 = string.Empty;
        //public static string builddate = string.Empty;
        public static int iRetryTime = new int();
        public static string strFW = string.Empty;
        public static string strProgID = string.Empty;
        public static string strTAG = string.Empty;
        public static string strRestart = string.Empty;
        public static int i = new int();
        public static int iMacIndex = new int();
        public static string strOKNG = string.Empty;

        public static string ftpUsername = "logi";
        public static string ftpPassword = "*h6%Ga710";

        public static string strApx500PassFail = "";
        public static string strScPassFail = "";

        public static bool CreateFtpDirectoryFalg =   true;

        public static string noteLine = ""; // 用於保存包含 "Note" 的行

        //public static bool FolderExists(string ftpUrl, NetworkCredential credentials)
        //{
        //    try
        //    {
        //        // 创建FtpWebRequest对象来列出文件夹内容
        //        FtpWebRequest request = (FtpWebRequest)WebRequest.Create(ftpUrl);
        //        request.Method = WebRequestMethods.Ftp.ListDirectory;
        //        request.Credentials = credentials;

        //        // 发送请求并获取响应
        //        using (FtpWebResponse response = (FtpWebResponse)request.GetResponse())
        //        {
        //            // 文件夹存在，可以处理响应（如读取文件夹内容）
        //            // 这里我们不需要处理任何东西，只需要检查文件夹是否存在
        //            return true;
        //        }
        //    }
        //    catch (WebException ex)
        //    {
        //        // 如果是450错误，则表示文件夹不存在
        //        // 其他错误可能表示不同的问题
        //        //return ((FtpWebResponse)ex.Response).StatusCode != FtpStatusCode.PathnameNotFound;
        //        return false;
        //    }
        //}
     
       
        bool WBA_XM()
        {
            string strBuf = string.Empty;
            string strSN2 = string.Empty;
            iRetryTime = 0;
            SetMsg(DateTime.Now.ToString(), UDF.COLOR.WORK);    //DEBUG

            if (g_btest == false)
            {
                SetMsg("等待机台进站延时...", UDF.COLOR.WORK);
                string Pdelay = ReadIniFile("TEST", "PATTERDELAY", GlobalConfig.sIniPath);
                if (Pdelay != "")
                {
                    System.Threading.Thread.Sleep(Convert.ToInt32(Pdelay));
                }
                else
                {
                    System.Threading.Thread.Sleep(2000);
                }
                g_btest = true;
            }

            if (g_bChangeModel == true )
            {
                if (SDriverX.g_modelInfo.sPart_no.Substring(3, 2).ToUpper() == "CN" || SDriverX.g_modelInfo.sPart_no.IndexOf("0395") > 1)
                {
                    if (AutoUpdateFile_RedMi()==false)
                    {
                        return false;
                    }
                }
                else
                {
                    if(AutoUpdateFile_Mi()==false)
                    {
                        return false;
                    }
                }
            }

            if (g_bAutoScan ==true)
            {
                ReSCAN2:
                SetMsg("第二次条码信息核对...", UDF.COLOR.WORK);
                if (Sick_scan_again(out strSN2)==false )
                {
                    goto ReSCAN2;
                }
                else
                {
                    if (strSN2 != SDriverX.g_modelInfo.sSn)
                    {
                        return false;
                    }
                }
            }
            g_btest = false;

            SetMsg(DateTime.Now.ToString(), UDF.COLOR.WORK);    //DEBUG
            return true;
        }

        private void DeleteFile(string sn)
        {
            try
            {
                foreach (var file in Directory.GetFiles (@"\\192.168.158.26\\cisco\\XM\\G34WQ\\", sn+"*.xls"))
                {
                    FileInfo fileinfo = new FileInfo(file);
                    fileinfo.Delete();
                }
            }
            catch
            {
                
            }
        }

        bool  check_result(string sn)
        {
            try
            {
                foreach (var file in Directory.GetFiles(@"\\192.168.158.26\\cisco\\XM\\G34WQ\\", sn + "*.xls"))
                {
                    FileInfo fileinfo = new FileInfo(file);
                    if (file.IndexOf("Pass")<1)
                    {
                        return false;

                    }
                    else
                    return true;
                    //fileinfo.Delete();
                }
            }
            catch
            {
                return false;
            }
            return false;
        }

        bool AutoUpdateFile_RedMi()
        {
            try
            {
                //网络位置定义
                string LocalFile = @"D:\OGC\AutoColorCalibrationToolv4.4.3_XiaomiG34WQ\Report\VerifyReportMSI.xls";
                FileInfo file = new FileInfo(LocalFile);
                //if (!file.Exists)
                //{
                    string ServerFile = @"\\192.168.158.25\te\setup\MPWBA\OGC\OGC_XIAOMI\AutoColorCalibrationToolv4.4.3_XiaomiG34WQ\Report\VerifyReportMSI.xls";
                    System.IO.File.Copy(ServerFile, LocalFile, true);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return false;
            }
            return true;
        }

        bool  AutoUpdateFile_Mi()
        {
            try
            {
                //网络位置定义
                string LocalFile = @"D:\OGC\AutoColorCalibrationToolv4.4.3_XiaomiG34WQ\Report\VerifyReportMSI.xls";
                FileInfo file = new FileInfo(LocalFile);
                //if (!file.Exists)
                //{
                    string ServerFile = @"\\192.168.158.25\te\setup\MPWBA\OGC\OGC_XIAOMI\AutoColorCalibrationToolv4.4.3_XiaomiG34WQ\Report\HW_Report\VerifyReportMSI.xls";
                    System.IO.File.Copy(ServerFile, LocalFile,true);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return false;
            }
            return true;
        }

 


    }
}

