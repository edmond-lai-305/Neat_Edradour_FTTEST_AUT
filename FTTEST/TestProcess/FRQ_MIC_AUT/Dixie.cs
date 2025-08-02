using AvtcExFunc;
using CommonDefine;
using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.SDriver;
using NEAT_HARRIS_AUDIO.UDFs;
using Renci.SshNet;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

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

namespace NEAT_HARRIS_AUDIO.TestProcess.FRQ_MIC_AUT
{
    class Dixie { }
}

namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
       

        public class FtpDirectoryCreator
        {
            //private static readonly string ftpServer = "10.2.100.49/Logi_data/DIXIE-A1-MIC/";
            private static readonly string ftpUser = "logi";
            private static readonly string ftpPass = "*h6%Ga710";

            public static void CreateFtpDirectoryRecursive(string directoryPath)
            {
                string[] directories = directoryPath.Split('/');
                string currentPath = "";

                foreach (string directory in directories)
                {
                    currentPath = System.IO.Path.Combine(currentPath, directory).TrimStart('/');
                    try
                    {
                        if (GlobalConfig.sMesEid.Substring(2, 3) == "AUT")
                        {
                            CreateDirectory_AUT(currentPath);
                        }
                        else
                        {
                            CreateDirectory(currentPath);
                        }
                    }
                    catch (WebException)
                    {
                        CreateFtpDirectoryFalg = false;
                        // Directory already exists or access denied.
                    }
                }
            }

            private static void CreateDirectory(string directoryPath)
            {
#if true //File http
                //(http File)
                try
                {
                    // string serverFile = @"\\10.2.100.73\Logi\test_file\DIXIE_T1_SAMPLE.csv";
                    //  string localFile = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v0_original\audio2024_0829\audio\DIXIE_T1_SAMPLE.csv";

                    using (WebClient client = new WebClient())//@@@
                    {
                        // 設置憑證
                        client.Credentials = new NetworkCredential(ftpUser, ftpPass);

                        //用於創建目錄
                        //string url = "http://10.2.100.73/Logi/test_file/DIXIE-A1-MIC/createDirectory";
                        // string url = @"\\10.2.100.73\Logi\test_file\";
                        string url = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\";
                        string temp = url + directoryPath;


                        if (!Directory.Exists(temp))
                        {
                            Directory.CreateDirectory(temp);
                            // return Ok("Directory created successfully.");
                        }
                    }
                }
                catch (WebException ex)
                {
                    // 處理 HTTP 請求錯誤
                    using (HttpWebResponse response = (HttpWebResponse)ex.Response)
                    {

                        if (response != null)
                        {
                            // Console.WriteLine($"Directory creation failed: {response.StatusDescription}");
                        }
                        else
                        {
                            // Console.WriteLine($"Directory creation failed: {ex.Message}");
                        }
                    }
                }

                //----------------------------------------------------------
#else //ftp
                FtpWebRequest request = (FtpWebRequest)WebRequest.Create($"ftp://10.2.100.49/Logi_data/DIXIE-A1-MIC/" + directoryPath);
                request.Method = WebRequestMethods.Ftp.MakeDirectory;
                request.Credentials = new NetworkCredential(ftpUser, ftpPass);

                using (FtpWebResponse response = (FtpWebResponse)request.GetResponse())
                {
                    // Status code 257 is the response for a successful directory creation.
                    if (response.StatusCode != FtpStatusCode.PathnameCreated)
                    {
                        throw new Exception($"Directory creation failed with status {response.StatusDescription}");
                    }
                }
#endif
            }

            private static void CreateDirectory_AUT(string directoryPath)
            {
#if true //File http
                //(http File)
                try
                {
                    // string serverFile = @"\\10.2.100.73\Logi\test_file\DIXIE_T1_SAMPLE.csv";
                    //  string localFile = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v0_original\audio2024_0829\audio\DIXIE_T1_SAMPLE.csv";

                    using (WebClient client = new WebClient())//@@@
                    {
                        // 設置憑證
                        client.Credentials = new NetworkCredential(ftpUser, ftpPass);

                        // 用於創建目錄
                        //string url = "http://10.2.100.73/Logi/test_file/DIXIE-T5-AUT/createDirectory";
                        // string url = @"\\10.2.100.73\Logi\test_file\";
                        string url = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\";
                        string temp = url + directoryPath;


                        if (!Directory.Exists(temp))
                        {
                            Directory.CreateDirectory(temp);
                            // return Ok("Directory created successfully.");
                        }
                    }
                }
                catch (WebException ex)
                {
                    // 處理 HTTP 請求錯誤
                    using (HttpWebResponse response = (HttpWebResponse)ex.Response)
                    {
                        if (response != null)
                        {
                            // Console.WriteLine($"Directory creation failed: {response.StatusDescription}");
                        }
                        else
                        {
                            // Console.WriteLine($"Directory creation failed: {ex.Message}");
                        }
                    }
                }


                //---------------------------------------------
#else //ftp
                FtpWebRequest request = (FtpWebRequest)WebRequest.Create($"ftp://10.2.100.49/Logi_data/DIXIE-T5-AUT/" + directoryPath);
                request.Method = WebRequestMethods.Ftp.MakeDirectory;
                request.Credentials = new NetworkCredential(ftpUser, ftpPass);

                using (FtpWebResponse response = (FtpWebResponse)request.GetResponse())
                {
                    // Status code 257 is the response for a successful directory creation.
                    if (response.StatusCode != FtpStatusCode.PathnameCreated)
                    {
                        throw new Exception($"Directory creation failed with status {response.StatusDescription}");
                    }
                }
#endif
            }
        }

        //---
        public static void UploadFile(string ftpUrl, string filePath, string username, string password)
        {
            UploadFile_boolValue = true;
            strUploadFileErrMsg = "";
#if false //http
            // 定義伺服器文件路徑和本地文件路徑
            // string serverFile = @"\\10.2.100.73\Logi\test_file\DIXIE_T1_SAMPLE.csv";
            //  string localFile = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v0_original\audio2024_0829\audio\DIXIE_T1_SAMPLE.csv";

            // 用戶名、密碼和域（如果沒有域，則設為空字符串）
            // string username = "logi";
            //  string password = "*h6%Ga710";


            try
            {
                using (WebClient client = new WebClient())
                {
                    // 設置憑證
                    client.Credentials = new NetworkCredential(username, password);

                    // 上傳文件到本地
                    client.UploadFile(ftpUrl, filePath);
                }
            }
            catch (Exception ex)
            {
                UploadFile_boolValue = false;
              
            }
#elif true  //sftp
            try
            {
                //string localFilePath, string remoteDirectory
                if (!System.IO.File.Exists(filePath))
                {
                    //Console.WriteLine("本地文件不存在：" + filePath);
                    strUploadFileErrMsg = "本地文件不存在：" + filePath;
                    UploadFile_boolValue = false;
                    return;
                }
                // 建立 SftpClient 並初始化連線資訊
                using (var client = new SftpClient("10.2.100.73", username, password))
                {
                    client.Connect(); // 連接到 SFTP 伺服器

                    if (client.IsConnected)
                    {
                        Console.WriteLine("SFTP 連線成功。");
                        //==========
                        /*
                        using (WebClient client = new WebClient())//@@@
                        {
                            // 設置憑證
                            client.Credentials = new NetworkCredential(ftpUser, ftpPass);

                            //用於創建目錄
                            //string url = "http://10.2.100.73/Logi/test_file/DIXIE-A1-MIC/createDirectory";
                            // string url = @"\\10.2.100.73\Logi\test_file\";
                            string url = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\";
                            string temp = url + directoryPath;


                            if (!Directory.Exists(temp))
                            {
                                Directory.CreateDirectory(temp);
                                // return Ok("Directory created successfully.");
                            }
                        }*/
                        //==============
                        /*
                        string path = "";
                        // 檢查遠端目錄是否存在，如果不存在則建立
                        //string path = @"/test_file/test_file2/";
                        if (GlobalConfig.sMesEid.Substring(2, 3) == "AUT")
                        {
                            path = @"/Logi_data/DIXIE-T5-AUT/";
                            if (!client.Exists(path))
                            {
                                client.CreateDirectory(path);
                                Console.WriteLine("遠端目錄已建立：" + "/Logi_data/DIXIE-T5-AUT/");
                            }
                        }
                        else
                        {
                             path = @"/Logi_data/DIXIE-A1-MIC/";
                            if (!client.Exists(path))
                            {
                                client.CreateDirectory(path);
                                Console.WriteLine("遠端目錄已建立：" + "/Logi_data/DIXIE-A1-MIC/");
                            }
                        }
                        */
                        string modifiedPath = ftpUrl.Replace(@"\\10.2.100.73\Logi", "").Replace("\\", "/");


                        // 開啟本地文件
                        using (var fileStream = new FileStream(filePath, FileMode.Open))
                        {
                            string remoteFilePath = "";
                            remoteFilePath = modifiedPath;
                            /*
                            if (GlobalConfig.sMesEid.Substring(2, 3) == "AUT")
                            {
                                // 確定遠端的文件路徑
                                remoteFilePath = "/Logi_data/DIXIE-T5-AUT" + "/" + System.IO.Path.GetFileName(filePath);

                            }
                            else
                            {
                                // 確定遠端的文件路徑
                                remoteFilePath = "/Logi_data/DIXIE-A1-MIC" + "/" + System.IO.Path.GetFileName(filePath);

                            }*/
                            // 將本地文件上傳到 SFTP 伺服器上的指定路徑
                            client.UploadFile(fileStream, remoteFilePath);
                            Console.WriteLine("文件上傳成功：" + remoteFilePath);
                        }
                    }
                    else
                    {
                        // Console.WriteLine("無法連接到 SFTP 伺服器。");
                        strUploadFileErrMsg = "無法連接到 SFTP 伺服器。";
                        UploadFile_boolValue = false;
                    }

                    client.Disconnect(); // 關閉連接
                    Console.WriteLine("SFTP 連線已關閉。");
                }
            }
            catch (Exception ex)
            {
                UploadFile_boolValue = false;
                // Console.WriteLine("上傳文件時出現錯誤：" + ex.Message);
                // Console.WriteLine("詳細錯誤資訊：" + ex.StackTrace);
                strUploadFileErrMsg = "(1)" + "上傳文件時出現錯誤：" + ex.Message + "(2)" + "詳細錯誤資訊：" + ex.StackTrace;
            }
#else//ftp
            // 创建FtpWebRequest对象
            FtpWebRequest request = (FtpWebRequest)WebRequest.Create(ftpUrl);
            request.Method = WebRequestMethods.Ftp.UploadFile;
            request.Credentials = new NetworkCredential(username, password);

            // 打开文件
            FileStream fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read);

            // 上传文件
            Stream requestStream = request.GetRequestStream();
            byte[] buffer = new byte[10240];
            int bytesRead;
            while ((bytesRead = fileStream.Read(buffer, 0, buffer.Length)) != 0)
            {
                requestStream.Write(buffer, 0, bytesRead);
            }

            // 关闭流和请求
            fileStream.Close();
            requestStream.Close();

            // 获取响应和关闭响应流
            FtpWebResponse response = (FtpWebResponse)request.GetResponse();
            response.Close();
#endif
        }

        //---
        bool SOUNDCHECK_AUTO_TEST()
        {
            iRetryTime = 0;
            //SetMsg("Check_Abnormal_Restart Times", UDF.COLOR.WORK);
            int retrytime = 0;
            string strTEXT = "";
            string AP_strTEXT = "";
            //bool SendReturnKey = false;
            int TextLen = 100;
            Byte[] byt = new Byte[TextLen];
            System.Threading.Thread.Sleep(5);
            string sn = textBoxSn.Text;
            g_bIO_Singal = false;
            bool SendReturnKey = false;
            textResult.Text = "";

            savelogs("[Test item name] : CHECK FTP FOLDER NAME");
            SetMsg("CHECK FTP FOLDER NAME.....", UDFs.UDF.COLOR.WORK2);
            System.Windows.Forms.Application.DoEvents();

            FtpDirectoryCreator.CreateFtpDirectoryRecursive("2Mic");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("6Mic");  //Tonal\Tonal_output
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("echo");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("L-Full-Range/wave");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("R-Full-Range/wave");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("L-Tweeter/wave");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("R-Tweeter/wave");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Tonal_noise/output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Tonal_noise/tonal_output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("UltraSound/wave");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("8L_test_result");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("8Mic_phase");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Shutter_1/output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Shutter_2/output");  //Tonal\Tonal_output
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Logs");
            if (CreateFtpDirectoryFalg == false)
            {
                savelogs("[Test item name] : CHECK FTP FOLDER NAME/[A21N1]FAIL");

            }
            else
            {
                savelogs("[Test item name] : CHECK FTP FOLDER NAME/PASS");
            }

            string passFile = @"D:\Dixie_8L\result\pass.txt";

            if (System.IO.File.Exists(passFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(passFile);//删除文件
            }

            string failFile = @"D:\Dixie_8L\result\fail.txt";

            if (System.IO.File.Exists(failFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(failFile);//删除文件
            }

            //string xlsFile = @"D:\Dixie_8L\8L_test_result\8L_Data.xlsx";

            //if (System.IO.File.Exists(xlsFile) == true)//查看文件是否存在
            //{
            //    System.IO.File.Delete(xlsFile);//删除文件
            //}
            savelogs("[Test item name] : CHECK SOUNDCHECK SN LABEL INPUT.....");
            SetMsg("CHECK SOUNDCHECK SN LABEL INPUT.....", UDFs.UDF.COLOR.WORK2);
            System.Windows.Forms.Application.DoEvents();
            string lpClassName = ReadIniFile("TEST", "ClassName", GlobalConfig.sIniPath);
            string lpWindowName = ReadIniFile("TEST", "WindowName", GlobalConfig.sIniPath);
            string result = "PASS";
            g_pMainHwnd = FindWindow(lpWindowName, lpClassName);

            if (g_pMainHwnd == 0)
            {
                SetMsg("[A21N2] Soundcheck Program not found", UDFs.UDF.COLOR.FAIL);


                string msgg2 = "[A21N2] Soundcheck Program not found";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg2 + "xxx";

                return false;
            }
#if false
            //Soundcheck Program not found Counter
            int scSnNotFoundCnt = 0;
            while (g_pMainHwnd == 0)
            {
              
                    scSnNotFoundCnt++;

                if (scSnNotFoundCnt > 3)//retry 3 times
                {
                    SetMsg("[A21N2] Soundcheck Program not found", UDFs.UDF.COLOR.FAIL);
                    return false;
                }


                //會中斷在這邊直到user關掉
                MessageBox.Show("Soundcheck Program not found (please check again!)  \n\r  " +
                    "scSnNotFoundCnt =" + scSnNotFoundCnt +
                    "\n\r Không tìm thấy chương trình soundcheck , vui lòng kiểm tra lại SoundCheck đã bật chưa, đồng thời đưa chuột chọn khung [Input SN]");

                //user關掉後等待三秒

                // SetMsgCntA1T5App("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)  " , UDFs.UDF.COLOR.WORK);
                // savelogs("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)  " );
                SetMsg("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)   1 sec", UDFs.UDF.COLOR.WORK);
                Thread.Sleep(1000);
                SetMsg("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)   2 sec", UDFs.UDF.COLOR.WORK);
                Thread.Sleep(1000);
                SetMsg("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)   3 sec", UDFs.UDF.COLOR.WORK);
                Thread.Sleep(1000);



            }
#endif

            // 将窗口前置
            SetForegroundWindow((IntPtr)g_pMainHwnd);
            // 等待一段时间确保窗口已激活
            Thread.Sleep(100);
            // 获取窗口位置
            RECT rect;
            GetWindowRect((IntPtr)g_pMainHwnd, out rect);
            // 计算相对坐标(460, 318)
            int x = rect.Left + 136;
            int y = rect.Top + 98;
            // 模拟鼠标点击
            ClickLeftMouse(x, y);
            //等待一段时间确保窗口已激活
            Thread.Sleep(100);
            //模拟键盘输入
            SimulateKeyboardInput(sn);

            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(1000);

            //g_pMainHwnd3 = FindWindow("LVDChild", "SoundCheck Demo-Viewer 21  - C:\Users\Administrator\Desktop");
            //if (g_pMainHwnd3==0)
            //{
            //    MessageBox.Show("SOUNDCHECK START界面找不到");
            //}
            // 将窗口前置
            SetForegroundWindow((IntPtr)40831210);
            // 等待一段时间确保窗口已激活
            Thread.Sleep(100);
            SetForegroundWindow((IntPtr)40831210);
            // 获取窗口位置
            RECT rect3;
            GetWindowRect((IntPtr)g_pMainHwnd, out rect3);
            // 计算相对坐标(460, 318)
            x = rect3.Left + 132;
            y = rect3.Top + 59;
            // 模拟鼠标点击
            ClickLeftMouse(x, y);
            //等待一段时间确保窗口已激活
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(500);
            ClickLeftMouse(x, y);
            System.Windows.Forms.Application.DoEvents();
            savelogs("[Test item name] : CHECK SOUNDCHECK SN LABEL INPUT...../PASS");

            savelogs("[Test item name] :SOUNDCHECK AUTO START.....");
            SetMsg("SOUNDCHECK AUTO START.....", UDFs.UDF.COLOR.WORK2);
            Int32 test_times = 0;
            do
            {
                strTEXT = "";

                retrytime++;
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(1000);

                if (g_bIO_Singal == true)
                {
                    SetMsg("[A21N3] test stop", UDFs.UDF.COLOR.FAIL);
                    return false;
                }

                //string PassPath = ReadIniFile("TEST", "soundcheck_result", GlobalConfig.sIniPath);
                //string sourcePASS = PassPath+@"\pass.txt";

                string PassPath = @"D:\Dixie_8L\result\pass.txt";
                if (System.IO.File.Exists(PassPath) == true)//查看文件是否存在
                {
                    textResult.Text = "PASS";
                    strTEXT = "PASS";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    //确认soundcheck test pass
                    //----------------
                    /*
                    if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
                    {
#if true //Apx500 phase detect
                        string APpassFile = @"D:\Dixie_8L\ap_result\pass.txt";

                        if (System.IO.File.Exists(APpassFile) == true)//查看文件是否存在
                        {
                            System.IO.File.Delete(APpassFile);//删除文件
                        }

                        string APfailFile = @"D:\Dixie_8L\ap_result\fail.txt";

                        if (System.IO.File.Exists(APfailFile) == true)//查看文件是否存在
                        {
                            System.IO.File.Delete(APfailFile);//删除文件
                        }

                        //string AP_lpClassName = "WindowsForms10.Window.8.app.0.213697a_r22_ad1";
                        string AP_lpClassName = "WindowsForms10.Window.8.app.0.213697a_r8_ad1";
                        string AP_lpWindowName = "Report File Name";
                        g_pMainHwnd2 = FindWindow(AP_lpClassName, AP_lpWindowName);
                        if (g_pMainHwnd2 == 0)
                        {
                            SetMsg("[A21N3] AP Program input sn  not found", UDFs.UDF.COLOR.FAIL);
                            return false;
                        }
                        int hWndX2 = 0;
                        //hWndX2 = FindControl(g_pMainHwnd2, "WindowsForms10.EDIT.app.0.213697a_r22_ad1", 1);
                        hWndX2 = FindControl(g_pMainHwnd2, "WindowsForms10.EDIT.app.0.213697a_r8_ad1", 1);
                        if (hWndX2 == 0)
                        {
                            SetMsg("[A21N3] AP程式按钮未显示，请点击", UDFs.UDF.COLOR.FAIL);
                            return false;
                        }
                        SetControlTextForInput(hWndX2, sn, SendReturnKey);
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(100);
                        PostMessage(hWndX2, VM_KEYDOWN, VK_RETURN, 0);

                        SetMsg("AP TEST START..", UDFs.UDF.COLOR.WORK2);

                        textResult.Text = "test";
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(1000);

                        int aptimes = 1;
                        savelogs("[Test item name] : AP TEST.. ");
                        do
                        {
                            if (aptimes > 60)
                                break;

                            //strTEXT = "";
                            // SetMsg("AP TEST.. " + aptimes, UDFs.UDF.COLOR.WORK);
                            SetMsgCntA1T5App("AP TEST.. " + aptimes, UDFs.UDF.COLOR.WORK);

                            string AP_Path = @"D:\Dixie_8L\ap_result\pass.txt";
                            if (System.IO.File.Exists(AP_Path) == true)//查看文件是否存在
                            {
                                textResult.Text = "PASS";
                                AP_strTEXT = "PASS";
                                System.Windows.Forms.Application.DoEvents();
                                System.Threading.Thread.Sleep(1000);
                                //int hWndX3 = 0;
                                //AP_lpClassName = "WindowsForms10.Window.8.app.0.213697a_r6_ad1";
                                //AP_lpWindowName = "Sequence";
                                //g_pMainHwnd2 = FindWindow(AP_lpClassName, AP_lpWindowName);
                                //if (g_pMainHwnd2 == 0)
                                //{
                                //    MessageBox.Show("AP PASS 窗体未找到");

                                //}
                                //hWndX3 = FindControl(g_pMainHwnd2, "WindowsForms10.BUTTON.app.0.213697a_r6_ad1", 1);
                                //if (hWndX3 == 0)
                                //{
                                //    MessageBox.Show("AP PASS 窗体OK按钮未找到");
                                //}
                                //System.Threading.Thread.Sleep(1000);
                                //ControlClick(hWndX3);
                                //System.Threading.Thread.Sleep(500);
                                //ControlClick(hWndX3);
                            }

                            AP_Path = @"D:\Dixie_8L\ap_result\fail.txt";
                            if (System.IO.File.Exists(AP_Path) == true)//查看文件是否存在
                            {
                                textResult.Text = "FAIL";
                                //AP_strTEXT = "PASS";
                                System.Windows.Forms.Application.DoEvents();
                                System.Threading.Thread.Sleep(4000);
                                SetMsg("[A21N4] AP TEST FAIL", UDFs.UDF.COLOR.FAIL);
                                return false;
                            }

                            System.Windows.Forms.Application.DoEvents();
                            System.Threading.Thread.Sleep(1000);
                            aptimes++;
                        }
                        while (AP_strTEXT != textResult.Text);

                        if (aptimes > 60)
                        {
                            string msgg = "[A21N17]AP TEST timeout over 60 sec";
                            SetMsg("[A21N17]AP TEST timeout over 60 sec" + aptimes, UDFs.UDF.COLOR.FAIL);
                            str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                            boolValue = false;
                            //return false;
                        }
                        else
                        {
                            savelogs("AP TEST.. aptimes = " + aptimes);
                            savelogs("[Test item name] : AP TEST.. /PASS");
                        }
#endif
                    }
                    */

                }
                /*
                if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
                {
                    string sourceFAIL = @"D:\Dixie_8L\result\fail.txt";
                    if (System.IO.File.Exists(sourceFAIL) == true)//查看文件是否存在
                    {
                        textResult.Text = "FAIL";
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(3000);
                        SetMsg("[A21N3] soundcheck test fail", UDFs.UDF.COLOR.FAIL);
                        if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                        {
                            // return false;
                        }
                        //return false;
                        boolValue = false;
                    }

                }

                */
                test_times++;
                if (strTEXT == "PASS")
                {
                    System.Windows.Forms.Application.DoEvents();
                    SetMsg("soundcheck auto test pass ...", UDFs.UDF.COLOR.PASS);
                }
                else
                {
                    //SetMsg("soundcheck auto test ..." + test_times, UDFs.UDF.COLOR.WORK);
                    SetMsgCntA1T5App("soundcheck auto test ..." + test_times, UDFs.UDF.COLOR.WORK);



                    if (test_times > 550)
                    {
                        string msgg = "[A21N16]Soundcheck timeout over 550 sec";
                        SetMsg("[A21N16]Soundcheck timeout over 550 sec" + test_times, UDFs.UDF.COLOR.FAIL);
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        boolValue = false;
                        break;
                        //return false;
                    }

                }
                this.TopMost = true;
            }
            while (strTEXT != result);
            savelogs("soundcheck auto test times = " + test_times);

            savelogs("[Test item name] :SOUNDCHECK AUTO START...../PASS");

            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(1000);
            SetMsg("all File data send to ftp,please wait ..." + test_times, UDFs.UDF.COLOR.WORK);

            savelogs("[Test item name] : check_soundcheck_wav_data");
            //8mic_phase
            if (check_soundcheck_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A21N6] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                boolValue = false;
                //return false;
            }
            savelogs("[Test item name] : check_soundcheck_wav_data/PASS");

            //===[tonal noise]=======================
#if false //read bat/bay/python/python
            int cntTonalResultTxtValueChec = 0;
            do
            {

                savelogs("[Test item name] : check_soundcheck_Tonal_noise_analyze");
                if (check_soundcheck_Tonal_noise_analyze(SDriverX.g_modelInfo.sSn) == false)
                {
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                    }
                    boolValue = false;
                    //return false;
                }
                savelogs("[Test item name] : check_soundcheck_Tonal_noise_analyze/PASS");
                savelogs("[Test item name] : check_soundcheck_Tonal_noise_wav_data");
                if (check_soundcheck_Tonal_noise_wav_data(SDriverX.g_modelInfo.sSn) == false)
                {
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                    }
                    SetMsg("[A21N8] check soundcheck Tonal_noise wav fail...", UDFs.UDF.COLOR.FAIL);

                    boolValue = false;
                    // return false;
                }
                savelogs("[Test item name] : check_soundcheck_Tonal_noise_wav_data/PASS");

                if (check_result_txt(sn) == false)
                {
                    // 2024/12/17
                    //retry tonal python exe

                    boolTonalNoiseT5 = false;
                    // SetMsg("=== [A21N21] check tonal result fail: ====" + textBoxPn.Text, UDFs.UDF.COLOR.FAIL);
                    // return false;
                    string msgg = "[A21N21] check tonal result fail: " + textBoxPn.Text;
                    SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    boolValue = false;
                    //========================

                    savelogs("[Retry tonal bat1/bat2/py1/py2 ] =" + cntTonalResultTxtValueChec);
                    cntTonalResultTxtValueChec++;


                    string resultTonal = "";
                    //(1)bat01 Tonal record
                    string bat01FilePath = @"D:\Dixie_8L\Tonal_noise\record_and_camera_preview_on_1.bat";
                    string bat01Args = "arg1 arg2"; // 如果有額外參數
                    resultTonal = RunExternalBat(bat01FilePath, bat01Args);
                    savelogs("(1)bat01(Tonal record) :" + resultTonal);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(1000);

                    //(2)bat2 Camera resolution
                    string bat02FilePath = @"D:\Dixie_8L\Tonal_noise\camera_resolution.bat";
                    string bat02Args = "arg1 arg2"; // 如果有額外參數
                    resultTonal = RunExternalBat(bat02FilePath, bat02Args);
                    savelogs("(2)bat02(Camera resolution) :" + resultTonal);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(6000);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(5000);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(5000);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(5000);

                    //(3)py01 wav aweigting gain
                    string py01FilePath = @"D:\Dixie_8L\Tonal_noise\Wav_A_weighting_gain_v1029\Wav_A_weighting_gain_v1029.exe";
                    string py01Args = "arg1 arg2"; // 如果有額外參數
                    resultTonal = RunExternalExe(py01FilePath, py01Args);
                    savelogs("(3)py01( wav aweigting gain) :" + resultTonal);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(500);


                    //(4)py02 Tonal analyze
                    string py02FilePath = @"D:\Dixie_8L\Tonal_noise\Tona_noise_test_v1118\Tona_noise_test_v1118.exe";
                    string py02Args = "arg1 arg2"; // 如果有額外參數
                    resultTonal = RunExternalExe(py02FilePath, py02Args);
                    savelogs("(4)py02(Tonal analyze) :" + resultTonal);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(500);

                }
                else
                {

                    boolTonalNoiseT5 = true;
                    savelogs("=== check tonal result  pass  ====");
                }
            }
            while (check_result_txt(sn) == false && cntTonalResultTxtValueChec <= 3);

#else


            savelogs("[Test item name] : check_soundcheck_Tonal_noise_analyze");
            if (check_soundcheck_Tonal_noise_analyze(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                }
                boolValue = false;
                //return false;
            }
            savelogs("[Test item name] : check_soundcheck_Tonal_noise_analyze/PASS");
            savelogs("[Test item name] : check_soundcheck_Tonal_noise_wav_data");
            if (check_soundcheck_Tonal_noise_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A21N8] check soundcheck Tonal_noise wav fail...", UDFs.UDF.COLOR.FAIL);

                boolValue = false;
                // return false;
            }
            savelogs("[Test item name] : check_soundcheck_Tonal_noise_wav_data/PASS");

            if (check_result_txt(sn) == false)
            {

                boolTonalNoiseT5 = false;
                // SetMsg("=== [A21N21] check tonal result fail: ====" + textBoxPn.Text, UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = "[A21N21] check tonal result fail: " + textBoxPn.Text;
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {

                boolTonalNoiseT5 = true;
                savelogs("=== check tonal result  pass  ====");
            }

#endif

            //============tonal noise end=============

            savelogs("[Test item name] : check_soundcheck_Shutter_1_wav_data");
            if (check_soundcheck_Shutter_1_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A21N9] check soundcheck shutter_1 wav fail...", UDFs.UDF.COLOR.FAIL);

                boolValue = false;
                // return false;
            }
            savelogs("[Test item name] : check_soundcheck_Shutter_1_wav_data/PASS");

            savelogs("[Test item name] : check_soundcheck_Shutter_2_wav_data");
            if (check_soundcheck_Shutter_2_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_soundcheck_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A21N6] soundcheck test ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A21N10] check soundcheck shutter_2 wav fail...", UDFs.UDF.COLOR.FAIL);

                boolValue = false;
                // return false;
            }
            savelogs("[Test item name] : check_soundcheck_Shutter_2_wav_data/PASS");
            /*
            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
            {
                savelogs("[Test item name] : check_soundcheck_ap_8mic_excel_data");
                if (check_soundcheck_ap_8mic_excel_data(SDriverX.g_modelInfo.sSn) == false)
                {
                    boolValue = false;
                    // return false;
                }
                savelogs("[Test item name] : check_soundcheck_ap_8mic_excel_data/PASS");
            }
            */
            savelogs("[Test item name] : check_soundcheck_excel_data");
            if (check_soundcheck_excel_data(SDriverX.g_modelInfo.sSn) == false)
            {
                boolValue = false;
                // return false;
            }

            savelogs("[Test item name] : check_soundcheck_excel_data/PASS");
            //========== 
            //bool boolValue = true;
            // 呼叫 ScDataOrgBtn_Click 並手動傳入參數
            CkOutputFormatBtn_Click(null, EventArgs.Empty);
            /*
             if (SEN66_CpuTempRatureCatAdb_Test_Function() == false)
             {
                 return false;
             }*/

            //==========

            savelogs("[Test item name] : check_all_outputFormatCsv");
            if (check_all_outputFormatCsv() == false)
            {
                boolValue = false;
                //return false;
                string msgg = "[A21N19] check_all_outputFormatCsv fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
            }
            savelogs("[Test item name] : check_all_outputFormatCsv/PASS");
            if (strScPassFail.Equals("F"))
            {
                SetMsg("[A21N23]SOUNDCHECK_test item fail", UDFs.UDF.COLOR.FAIL);
                boolValue = false;

                string msgg = "[A21N23]SOUNDCHECK_test item fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
            }
            if (boolValue == false)
            {
                return false;
            }

            return true;
        }
        //---
        bool check_soundcheck_ap_8mic_excel_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            SetMsg("check ap 8mic phase test raw file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            //ch1
            //string sourceTonal_ch1 = @"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\AUT_AP_8MIC.xlsx";
            string sourceTonal_ch1 = @"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\" + sn + ".xlsx";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N11] D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\AUT_AP_8MIC.xlsx not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                // string ftpUrl_ch1 = "http://10.2.100.73/Logi/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_AUT_AP_8MIC.xlsx";
                string ftpUrl_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_AUT_AP_8MIC.xlsx";
                UploadFile(ftpUrl_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }
            //SetMsg("check ap 8mic phase test raw file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            ////ch1
            //string sourceAP_Result = @"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\" + sn + ".xlsx";
            //if (System.IO.File.Exists(sourceAP_Result) == false)//查看文件是否存在
            //{
            //    SetMsg(@"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\" + sn +".xlsx not find", UDFs.UDF.COLOR.FAIL);
            //    return false;
            //}
            //string ftpUrl_AP_Result = "ftp://10.2.100.73/Logi/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8mic_phase_test_raw.xlsx";
            //UploadFile(ftpUrl_AP_Result, sourceAP_Result, ftpUsername, ftpPassword);


            return true;
        }

        bool check_soundcheck_Tonal_noise_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            SetMsg("analyze Tonal noise wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            //@@@@@
            /*
            //ch1
            string sourceTonal_ch1 = @"D:\Dixie_8L\Tonal_noise\output\ch1_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch1_51db = @"D:\Dixie_8L\Tonal_noise\output\ch1_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch1_51db) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch1_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_ch1_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch1_51db, sourceTonal_ch1_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch2
            string sourceTonal_ch2 = @"D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch2) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_ch2, sourceTonal_ch2, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch2_51db = @"D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch2_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_ch2_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch2_51db, sourceTonal_ch2_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch3
            string sourceTonal_ch3 = @"D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch3) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch3= "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_ch3, sourceTonal_ch3, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch3_51db = @"D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch3_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch3_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_ch3_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch3_51db, sourceTonal_ch3_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch4
            string sourceTonal_ch4 = @"D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch4) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_ch4, sourceTonal_ch4, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch4_51db = @"D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch4_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch4_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_ch4_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch4_51db, sourceTonal_ch4_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch5
            string sourceTonal_ch5 = @"D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch5) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_ch5, sourceTonal_ch5, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch5_51db = @"D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch5_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch5_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_ch5_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch5_51db, sourceTonal_ch5_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch6
            string sourceTonal_ch6 = @"D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch6) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_ch6, sourceTonal_ch6, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch6_51db = @"D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch6_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch6_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch6_51db, sourceTonal_ch6_51db, ftpUsername, ftpPassword);
            }
            //=============
            string sourceTonal_ch7_51db = @"D:\Dixie_8L\Tonal_noise\output\ch7_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch7_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch7_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch7_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch7_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch7_51db, sourceTonal_ch7_51db, ftpUsername, ftpPassword);
            }
            //==============
            string sourceTonal_ch8_51db = @"D:\Dixie_8L\Tonal_noise\output\ch8_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch8_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N8] D:\Dixie_8L\Tonal_noise\output\ch8_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch8_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch8_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch8_51db, sourceTonal_ch8_51db, ftpUsername, ftpPassword);
            }
            //==============
            if (UploadFile_boolValue == false)
            {
                // SetMsg(, UDF.COLOR.FAIL);
                string msgg = "[A21N8] UploadFile fail - check_soundcheck_Tonal_noise_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }

        bool check_soundcheck_Shutter_1_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            SetMsg("update Shutter_1 wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            //@@@@@
            /*
            //ch1
            string sourceTonal_ch1 = @"D:\Dixie_8L\Shutter_1\output\ch1_a_weighted.wav";
            ch1_a_weighted_plus_51db
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch1_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch1 = "   ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch1_51db = @"D:\Dixie_8L\Shutter_1\output\ch1_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch1_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch1_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch1_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_ch1_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch1_51db, sourceTonal_ch1_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch2
            string sourceTonal_ch2 = @"D:\Dixie_8L\Shutter_1\output\ch2_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch2) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch2_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_ch2, sourceTonal_ch2, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch2_51db = @"D:\Dixie_8L\Shutter_1\output\ch2_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch2_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch2_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_ch2_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch2_51db, sourceTonal_ch2_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch3
            string sourceTonal_ch3 = @"D:\Dixie_8L\Shutter_1\output\ch3_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch3) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch3_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_ch3, sourceTonal_ch3, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch3_51db = @"D:\Dixie_8L\Shutter_1\output\ch3_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch3_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch3_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch3_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_ch3_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch3_51db, sourceTonal_ch3_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch4
            string sourceTonal_ch4 = @"D:\Dixie_8L\Shutter_1\output\ch4_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch4) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch4_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_ch4, sourceTonal_ch4, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch4_51db = @"D:\Dixie_8L\Shutter_1\output\ch4_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch4_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch4_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch4_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_ch4_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch4_51db, sourceTonal_ch4_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch5
            string sourceTonal_ch5 = @"D:\Dixie_8L\Shutter_1\output\ch5_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch5) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch5_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_ch5, sourceTonal_ch5, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch5_51db = @"D:\Dixie_8L\Shutter_1\output\ch5_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch5_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch5_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch5_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_ch5_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch5_51db, sourceTonal_ch5_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch6
            string sourceTonal_ch6 = @"D:\Dixie_8L\Shutter_1\output\ch6_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch6) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_ch6, sourceTonal_ch6, ftpUsername, ftpPassword);
            }*/
            string sourceTonal_ch6_51db = @"D:\Dixie_8L\Shutter_1\output\ch6_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch6_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch6_51db.wav";
                string ftpUrl_ch6_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch6_51db.wav";
                UploadFile(ftpUrl_ch6_51db, sourceTonal_ch6_51db, ftpUsername, ftpPassword);
            }
            //=====================

            string sourceTonal_ch7_51db = @"D:\Dixie_8L\Shutter_1\output\ch7_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch7_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch7_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch6_51db.wav";
                string ftpUrl_ch7_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch7_51db.wav";
                UploadFile(ftpUrl_ch7_51db, sourceTonal_ch7_51db, ftpUsername, ftpPassword);
            }
            //=====================

            string sourceTonal_ch8_51db = @"D:\Dixie_8L\Shutter_1\output\ch8_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch8_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N9] D:\Dixie_8L\Shutter_1\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N9] D:\Dixie_8L\Shutter_1\output\ch8_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_1/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch6_51db.wav";
                string ftpUrl_ch8_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "ftpUrl_ch8_51db.wav";
                UploadFile(ftpUrl_ch8_51db, sourceTonal_ch8_51db, ftpUsername, ftpPassword);
            }
            //=====================
            if (UploadFile_boolValue == false)
            {
                // SetMsg(, UDF.COLOR.FAIL);
                // return false;
                string msgg = "[A21N9] UploadFile fail - check_soundcheck_Shutter_1_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }

        bool check_soundcheck_Shutter_2_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            //@@@@@
            SetMsg("update Shutter_2 wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            /*
            //ch1
            string sourceTonal_ch1 = @"D:\Dixie_8L\Shutter_2\output\ch1_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch1_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch1_51db = @"D:\Dixie_8L\Shutter_2\output\ch1_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch1_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch1_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch1_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_ch1_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch1_51db, sourceTonal_ch1_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch2
            string sourceTonal_ch2 = @"D:\Dixie_8L\Shutter_2\output\ch2_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch2) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch2_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_ch2, sourceTonal_ch2, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch2_51db = @"D:\Dixie_8L\Shutter_2\output\ch2_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch2_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch2_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch2_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_ch2_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch2_51db, sourceTonal_ch2_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch3
            string sourceTonal_ch3 = @"D:\Dixie_8L\Shutter_2\output\ch3_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch3) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch3_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_ch3, sourceTonal_ch3, ftpUsername, ftpPassword);
            }*/

            string sourceTonal_ch3_51db = @"D:\Dixie_8L\Shutter_2\output\ch3_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch3_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch3_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch3_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_ch3_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch3_51db, sourceTonal_ch3_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch4
            string sourceTonal_ch4 = @"D:\Dixie_8L\Shutter_2\output\ch4_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch4) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch4_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_ch4, sourceTonal_ch4, ftpUsername, ftpPassword);
            }
            */

            string sourceTonal_ch4_51db = @"D:\Dixie_8L\Shutter_2\output\ch4_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch4_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch4_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch4_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_ch4_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch4_51db, sourceTonal_ch4_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch5
            string sourceTonal_ch5 = @"D:\Dixie_8L\Shutter_2\output\ch5_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch5) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch5_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_ch5, sourceTonal_ch5, ftpUsername, ftpPassword);
            }
            */

            string sourceTonal_ch5_51db = @"D:\Dixie_8L\Shutter_2\output\ch5_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch5_51db) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch5_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch5_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_ch5_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch5_51db, sourceTonal_ch5_51db, ftpUsername, ftpPassword);
            }
            /*
            //ch6
            string sourceTonal_ch6 = @"D:\Dixie_8L\Shutter_2\output\ch6_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch6) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_ch6, sourceTonal_ch6, ftpUsername, ftpPassword);
            }
            */
            string sourceTonal_ch6_51db = @"D:\Dixie_8L\Shutter_2\output\ch6_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch6_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch6_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch6_51db, sourceTonal_ch6_51db, ftpUsername, ftpPassword);
            }
            //=====================

            string sourceTonal_ch7_51db = @"D:\Dixie_8L\Shutter_2\output\ch7_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch7_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch7_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch7_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch7_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch7_51db, sourceTonal_ch7_51db, ftpUsername, ftpPassword);
            }
            //=====================

            string sourceTonal_ch8_51db = @"D:\Dixie_8L\Shutter_2\output\ch8_a_weighted_plus_51db.wav";
            if (System.IO.File.Exists(sourceTonal_ch8_51db) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N10] D:\Dixie_8L\Shutter_2\output\ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N10] D:\Dixie_8L\Shutter_2\output\ch8_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl_ch6_51db = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Shutter_2/output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_ch8_51db = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch8_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_ch8_51db, sourceTonal_ch8_51db, ftpUsername, ftpPassword);
            }
            //=====================

            if (UploadFile_boolValue == false)
            {
                //SetMsg(, UDF.COLOR.FAIL);
                string msgg = "[A21N10] UploadFile fail - check_soundcheck_Shutter_2_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }
        bool check_soundcheck_Tonal_noise_analyze(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            SetMsg("analyze Tonal noise png file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            //@@@@@
            //string sourceTonal_ch1 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch1_a_weighted.png";
            string sourceTonal_ch1 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch1_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch1_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                //string ftpUrl_Tonal_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted.png";
                string ftpUrl_Tonal_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }

            // string sourceTonal_ch2 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch2_a_weighted.png";
            string sourceTonal_ch2 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch2_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch2) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch2_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch2_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                //string ftpUrl_Tonal_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted.png";
                string ftpUrl_Tonal_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch2, sourceTonal_ch2, ftpUsername, ftpPassword);
            }

            //string sourceTonal_ch3 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch3_a_weighted.png";
            string sourceTonal_ch3 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch3_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch3) == false)//查看文件是否存在
            {
                //  SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch3_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                //  return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch3_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                //string ftpUrl_Tonal_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted.png";
                string ftpUrl_Tonal_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch3, sourceTonal_ch3, ftpUsername, ftpPassword);
            }

            //string sourceTonal_ch4 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch4_a_weighted.png";
            string sourceTonal_ch4 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch4_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch4) == false)//查看文件是否存在
            {
                //  SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch4_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                //  return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch4_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                //string ftpUrl_Tonal_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted.png";
                string ftpUrl_Tonal_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch4, sourceTonal_ch4, ftpUsername, ftpPassword);
            }

            //string sourceTonal_ch5 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch5_a_weighted.png";
            string sourceTonal_ch5 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch5_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch5) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch5_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch5_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                //string ftpUrl_Tonal_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted.png";
                string ftpUrl_Tonal_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch5, sourceTonal_ch5, ftpUsername, ftpPassword);
            }

            //string sourceTonal_ch6 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png";
            string sourceTonal_ch6 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch6_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch6) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch6_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                // string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.png";
                string ftpUrl_Tonal_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch6, sourceTonal_ch6, ftpUsername, ftpPassword);
            }
            //=================
            //string sourceTonal_ch6 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png";
            string sourceTonal_ch7 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch7_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch7) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch7_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                // string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.png";
                string ftpUrl_Tonal_ch7 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch7_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch7, sourceTonal_ch7, ftpUsername, ftpPassword);
            }
            //=================
            //string sourceTonal_ch6 = @"D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png";
            string sourceTonal_ch8 = @"D:\Dixie_8L\Tonal_noise\tonal_output\ch8_a_weighted_plus_51db.png";
            if (System.IO.File.Exists(sourceTonal_ch8) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N7] D:\Dixie_8L\Tonal_noise\Tonal_output\ch6_a_weighted.png not found", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\ch8_a_weighted_plus_51db.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                // string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch6_a_weighted.png";
                string ftpUrl_Tonal_ch8 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_ch8_a_weighted_plus_51db.png";
                UploadFile(ftpUrl_Tonal_ch8, sourceTonal_ch8, ftpUsername, ftpPassword);
            }
            //=================
            string sourceTonal_txt = @"D:\Dixie_8L\Tonal_noise\tonal_output\result.txt";
            if (System.IO.File.Exists(sourceTonal_txt) == false)//查看文件是否存在
            {
                //  SetMsg(, UDFs.UDF.COLOR.FAIL);
                //  return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\tonal_output\result.txt not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

            }
            else
            {
                // string ftpUrl_Tonal_txt = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/Tonal_output/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_result.txt";
                string ftpUrl_Tonal_txt = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\Tonal_output\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_result.txt";
                UploadFile(ftpUrl_Tonal_txt, @"D:\Dixie_8L\Tonal_noise\tonal_output\result.txt", ftpUsername, ftpPassword);
            }

            string sourceTonal_fps = @"D:\Dixie_8L\Tonal_noise\resolution.txt";
            if (System.IO.File.Exists(sourceTonal_fps) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N7] D:\Dixie_8L\Tonal_noise\resolution.txt not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // string ftpUrl_Tonal_fps = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/Tonal_noise/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_resolution.txt";
                string ftpUrl_Tonal_fps = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_resolution.txt";
                UploadFile(ftpUrl_Tonal_fps, @"D:\Dixie_8L\Tonal_noise\resolution.txt", ftpUsername, ftpPassword);
            }

            //@@@2024/10/08
            if (System.IO.File.Exists(@"D:\Dixie_8L\Tonal_noise\fps.txt") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal_noise fps.txt not find");
                // SetMsg(@, UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = "[A21N7] Tonal_noise fps.txt not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                string ftpUrl6_Tonal_fps = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "_fps.txt";
                UploadFile(ftpUrl6_Tonal_fps, @"D:\Dixie_8L\Tonal_noise\fps.txt", ftpUsername, ftpPassword);
            }

            if (UploadFile_boolValue == false)
            {
                // SetMsg(, UDF.COLOR.FAIL);
                // return false;
                string msgg = "[A21N7] UploadFile fail - check_soundcheck_Tonal_noise_analyze";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                savelogs(strUploadFileErrMsg);
            }

            if (check_result_txt(sn) == false)
            {
                boolTonalNoiseT5 = false;
                // SetMsg("=== [A21N21] check tonal result fail: ====" + textBoxPn.Text, UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = "[A21N21] check tonal result fail: " + textBoxPn.Text;
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                boolTonalNoiseT5 = true;
                savelogs("=== check tonal result  pass  ====");
            }

            check_retry_result_txt(@"D:\Dixie_8L\Tonal_noise\tonal_output\retry_result.txt");




            return true;
        }
        bool check_soundcheck_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            SetMsg("update 8L mic wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);

            string sourceFile_mi = @"D:\Dixie_8L\2Mic\mi.wav";
            if (System.IO.File.Exists(sourceFile_mi) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\2Mic\mi.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                SetMsg("copy mi.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK2);
                //string ftpUrl_MIC_mi = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/2Mic/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_mi.wav";
                string ftpUrl_MIC_mi = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\2Mic\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_mi.wav";
                UploadFile(ftpUrl_MIC_mi, @"D:\Dixie_8L\2Mic\mi.wav", ftpUsername, ftpPassword);
            }
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(500);

            string sourceFile_mic = @"D:\Dixie_8L\2Mic\mic.wav";
            if (System.IO.File.Exists(sourceFile_mic) == false)//查看文件是否存在
            {
                //MessageBox.Show("tx1.wav not find")
                // SetMsg(@"[A21N5] D:\Dixie_8L\2Mic\mic.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\2Mic\mic.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                // string ftpUrl_MIC_mic = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/2Mic/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_mic.wav";
                string ftpUrl_MIC_mic = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\2Mic\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_mic.wav";
                UploadFile(ftpUrl_MIC_mic, @"D:\Dixie_8L\2Mic\mic.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_tx = @"D:\Dixie_8L\6Mic\tx.wav";
            if (System.IO.File.Exists(sourceFile_tx) == false)//查看文件是否存在
            {
                //MessageBox.Show("tx1.wav not find")
                //SetMsg(@"[A21N5] D:\Dixie_8L\6Mic\tx.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\6Mic\tx.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                // string ftpUrl_MIC_tx = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/6Mic/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_tx.wav";
                string ftpUrl_MIC_tx = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\6Mic\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_tx.wav";
                UploadFile(ftpUrl_MIC_tx, @"D:\Dixie_8L\6Mic\tx.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_echo = @"D:\Dixie_8L\echo\echo.wav";
            if (System.IO.File.Exists(sourceFile_echo) == false)//查看文件是否存在
            {
                //MessageBox.Show("tx1.wav not find")
                //SetMsg(@"[A21N5] D:\Dixie_8L\echo\echo.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\echo\echo.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_echo = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/echo/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_echo.wav";
                string ftpUrl_echo = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\echo\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_echo.wav";
                UploadFile(ftpUrl_echo, @"D:\Dixie_8L\echo\echo.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_L_fullrange = @"D:\Dixie_8L\L-Full-Range\wave\L_FullRange.wav";
            if (System.IO.File.Exists(sourceFile_L_fullrange) == false)//查看文件是否存在
            {
                //MessageBox.Show("tx1.wav not find")
                //SetMsg(", UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\L-Full-Range\wave\L_FullRange.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_L_fullrange = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/L-Full-Range/wave/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_L_FullRange.wav";
                string ftpUrl_L_fullrange = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\L-Full-Range/wave\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_L_FullRange.wav";
                UploadFile(ftpUrl_L_fullrange, @"D:\Dixie_8L\L-Full-Range\wave\L_FullRange.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_R_fullrange = @"D:\Dixie_8L\R-Full-Range\wave\R_FullRange.wav";
            if (System.IO.File.Exists(sourceFile_R_fullrange) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\R-Full-Range\wave\R_FullRange.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_R_fullrange = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/R-Full-Range/wave/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_R_FullRange.wav";
                string ftpUrl_R_fullrange = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\R-Full-Range/wave\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_R_FullRange.wav";
                UploadFile(ftpUrl_R_fullrange, @"D:\Dixie_8L\R-Full-Range\wave\R_FullRange.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_L_Tweeter = @"D:\Dixie_8L\L-Tweeter\wave\L_Tweeter.wav";
            if (System.IO.File.Exists(sourceFile_L_Tweeter) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\L-Tweeter\wave\L_Tweeter.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_L_Tweeter = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/L-Tweeter/wave/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_L_Tweeter.wav";
                string ftpUrl_L_Tweeter = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\L-Tweeter/wave\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_L_Tweeter.wav";
                UploadFile(ftpUrl_L_Tweeter, @"D:\Dixie_8L\L-Tweeter\wave\L_Tweeter.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_R_Tweeter = @"D:\Dixie_8L\R-Tweeter\wave\R_Tweeter.wav";
            if (System.IO.File.Exists(sourceFile_R_Tweeter) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\L-Tweeter\wave\R_Tweeter.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                // string ftpUrl_R_Tweeter = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/R-Tweeter/wave/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_R_Tweeter.wav";
                string ftpUrl_R_Tweeter = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\R-Tweeter/wave\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_R_Tweeter.wav";
                UploadFile(ftpUrl_R_Tweeter, @"D:\Dixie_8L\R-Tweeter\wave\R_Tweeter.wav", ftpUsername, ftpPassword);
            }

            string sourceFile_UltraSound = @"D:\Dixie_8L\UltraSound\wave\UltraSound.wav";
            if (System.IO.File.Exists(sourceFile_UltraSound) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A21N5] D:\Dixie_8L\UltraSound\wave\UltraSound.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_UltraSound = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/UltraSound/wave/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_UltraSound.wav";
                string ftpUrl_UltraSound = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\UltraSound/wave\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_UltraSound.wav";
                UploadFile(ftpUrl_UltraSound, @"D:\Dixie_8L\UltraSound\wave\UltraSound.wav", ftpUsername, ftpPassword);
            }
            /*
            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
            {
#if true //Apx500 phase detect
                string sourceFile_8mic_phase = @"D:\Dixie_8L\8Mic_phase\8mic_phase.wav";
                if (System.IO.File.Exists(sourceFile_8mic_phase) == false)//查看文件是否存在
                {
                    //SetMsg(, UDFs.UDF.COLOR.FAIL);
                    string msgg = @"[A21N5] D:\Dixie_8L\8Mic_phase\8mic_phase.wav not find";
                    SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    boolValue = false;
                    //return false;
                }
                else
                {
                    //string ftpUrl_8mic_phase = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8Mic_phase/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8mic_phase.wav";
                    string ftpUrl_8mic_phase = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8Mic_phase\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8mic_phase.wav";
                    UploadFile(ftpUrl_8mic_phase, @"D:\Dixie_8L\8Mic_phase\8mic_phase.wav", ftpUsername, ftpPassword);
                }
#endif
            }
            */
            if (UploadFile_boolValue == false)
            {
                //SetMsg("[A21N5] UploadFile fail", UDF.COLOR.FAIL);
                string msgg = "[A21N5] UploadFile fail -  check_soundcheck_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
                savelogs(strUploadFileErrMsg);
            }
            //string sourceFile_phase = @"D:\Dixie_8L\8Mic_phase\phase.wav";
            //if (System.IO.File.Exists(sourceFile_phase) == false)//查看文件是否存在
            //{
            //    SetMsg(@"D:\Dixie_8L\8Mic_phase\phase.wav not find", UDFs.UDF.COLOR.FAIL);
            //    return false;
            //}
            //string ftpUrl_phase = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8Mic_phase/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_phase.wav";
            //UploadFile(ftpUrl_phase, @"D:\Dixie_8L\8Mic_phase\phase.wav", ftpUsername, ftpPassword);
            return true;
        }


        bool AP_AUTO_TEST()
        {
            iRetryTime = 0;
            //SetMsg("Check_Abnormal_Restart Times", UDF.COLOR.WORK);
            int retrytime = 0;
            int retrytime1 = 0;
            string strTEXT = "";
            bool SendReturnKey = false;
            int TextLen = 100;
            Byte[] byt = new Byte[TextLen];
        reopen:
            System.Threading.Thread.Sleep(5);
            string sn = textBoxSn.Text;
            g_bIO_Singal = false;
            textResult.Text = "";
            savelogs("[Test item name] : CHECK FTP FOLDER NAME ");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Shutter_1/output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Shutter_2/output");  //Tonal\Tonal_output
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Tonal/Tonal_output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Tonal/output");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Mic");
            FtpDirectoryCreator.CreateFtpDirectoryRecursive("Logs");
            savelogs("[Test item name] : CHECK FTP FOLDER NAME /PASS");
            if (CreateFtpDirectoryFalg == false)
            {
                savelogs("[Test item name] : CHECK FTP FOLDER NAME/[A20N1]FAIL");

            }
            else
            {
                savelogs("[Test item name] : CHECK FTP FOLDER NAME/PASS");
            }

            string passFile = @"D:\Dixie AV bar test\result\pass.txt";

            if (System.IO.File.Exists(passFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(passFile);//删除文件
            }

            string failFile = @"D:\Dixie AV bar test\result\fail.txt";

            if (System.IO.File.Exists(failFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(failFile);//删除文件
            }
            //AV sound bar SN
            string xlsFile = @"D:\Dixie_AV_Bar_AP_Data\" + SDriverX.g_modelInfo.sSn + ".xlsx";

            if (System.IO.File.Exists(xlsFile) == true)//查看文件是否存在
            {
                System.IO.File.Delete(xlsFile);//删除文件
            }
            savelogs("[Test item name] : CHECK AP SN LABEL INPUT....");

            string lpClassName = ReadIniFile("TEST", "ClassName", GlobalConfig.sIniPath);
            //string lpWindowName = "WindowsForms10.Window.8.app.0.33c0d9d";
            string lpWindowName = ReadIniFile("TEST", "WindowName", GlobalConfig.sIniPath);
            string result = "PASS";
            retrytime1 = 0;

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
            int hWndX2 = 0;
            string lpWindowName2 = ReadIniFile("TEST", "dhk_WindowName", GlobalConfig.sIniPath);
            if (lpWindowName2 == "")
            {
                hWndX2 = FindControl(g_pMainHwnd, "WindowsForms10.EDIT.app.0.13965fa_r9_ad1", 1);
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

            //发送sn到AP对话框
            SetControlTextForInput(hWndX2, sn, SendReturnKey);
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(100);

            //SendMessage((IntPtr)hWndX2, VM_KEYDOWN, VK_RETURN, 0);
            int hWndX4 = 0;
            string lpWindowName3 = ReadIniFile("TEST", "ok_WindowName", GlobalConfig.sIniPath);
            if (lpWindowName3 == "")
            {
                hWndX4 = FindControl(g_pMainHwnd, "WindowsForms10.BUTTON.app.0.13965fa_r9_ad1", 2);
            }
            else
            {
                hWndX4 = FindControl(g_pMainHwnd, lpWindowName3, 2);
            }

            //WindowsForms10.EDIT.app.0.13965fa_r9_ad1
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
            }
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(100);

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
                g_pMainHwnd2 = FindWindow(lpWindowName, lpClassName);
                System.Windows.Forms.Application.DoEvents();
                if (g_pMainHwnd2 != 0)
                {
                    lpWindowName = ReadIniFile("TEST", "Sequence_WindowName", GlobalConfig.sIniPath);
                    int hWndX3 = FindControl(g_pMainHwnd2, lpWindowName, 1);
                    SendMessage((IntPtr)hWndX3, WM_GETTEXT, TextLen + 1, byt);
                    string str = Encoding.Default.GetString(byt).Replace("\0", "");
                    strTEXT = str;
                    System.Threading.Thread.Sleep(50);
                    System.Windows.Forms.Application.DoEvents();
                }

                if (strTEXT == "Passed" || strTEXT == "DonesStrip1")
                {

                    textResult.Text = "PASS";
                    strTEXT = "PASS";
                }
                else if (strTEXT == "Failed")
                {
                    textResult.Text = "FAIL";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(6000);
                    if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        return false;
                    }
                    SetMsg("[A20N3] ap test fail", UDFs.UDF.COLOR.FAIL);
                    return false;

                }
                else if (ResultCheck(strTEXT, "Failed") == true)
                {
                    textResult.Text = "FAIL";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(4000);
                    if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                    {
                        SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                        return false;
                    }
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
                    //int hWndX6 = FindControl(g_pMainHwnd, "WindowsForms10.Window.8.app.0.33c0d9d", 4);
                    //System.Threading.Thread.Sleep(50);
                    //SendMessage((IntPtr)hWndX6, WM_GETTEXT, TextLen + 1, byt);
                    //string str2 = Encoding.Default.GetString(byt).Replace("\0", "");
                    ////strTEXT = str;
                    //textBoxAck.AppendText(str2.Replace("\0", "").Replace("\u0001", "").Replace("\u0002", "") + "\r\n");
                }





                string sourceXlsx = @"D:\Dixie AV bar test\result\pass.txt";

                if (System.IO.File.Exists(sourceXlsx) == true)//查看文件是否存在
                {
                    textResult.Text = "PASS";
                    strTEXT = "PASS";
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(6000);
                }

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
                    if (test_times > 420)
                    {
                        string msgg = "[A20N15]ap auto test timeout over 420 sec";
                        SetMsg("[A20N15]ap auto test timeout over 420 sec" + test_times, UDFs.UDF.COLOR.FAIL);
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

            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(1000);
            SetMsg("all File data send to server,please wait ..." + test_times, UDFs.UDF.COLOR.WORK);
            ///Application.DoEvents();

            //SDriverX.g_modelInfo.sSn;
            //return true;
            savelogs("[Test item name] : check_wav_data ");
            if (check_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                // return false;
                boolValue = false;
            }
            savelogs("[Test item name] : check_wav_data /PASS");
            /*
            savelogs("[Test item name] : check_Tonal_wav_data ");
            if (check_Tonal_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A20N6] check Tonal wav fail...", UDFs.UDF.COLOR.FAIL);
                // return false;
                boolValue = false;
            }
            savelogs("[Test item name] : check_Tonal_wav_data /PASS");
            */
            /*
            savelogs("[Test item name] : check_Tonal_noise_analyze ");
            if (check_Tonal_noise_analyze(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                //SetMsg("analyze Tonal noise fail...", UDFs.UDF.COLOR.FAIL);
                //return false;
                boolValue = false;
            }
            savelogs("[Test item name] : check_Tonal_noise_analyze /PASS");
            */
            /*
            savelogs("[Test item name] : check_Shutter_1_wav_data ");
            if (check_Shutter_1_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A20N8] check shutter_1 wav fail...", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            savelogs("[Test item name] : check_Shutter_1_wav_data /PASS");
            savelogs("[Test item name] : check_Shutter_2_wav_data ");
            if (check_Shutter_2_wav_data(SDriverX.g_modelInfo.sSn) == false)
            {
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(4000);
                if (check_excel_data_ng(SDriverX.g_modelInfo.sSn) == false)
                {
                    SetMsg("[A20N4] ap file ng", UDFs.UDF.COLOR.FAIL);
                }
                SetMsg("[A20N9] check shutter_2 wav fail...", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            savelogs("[Test item name] : check_Shutter_2_wav_data /PASS");
            */
            savelogs("[Test item name] : check_excel_data ");
            if (check_excel_data(SDriverX.g_modelInfo.sSn) == false)
            {
                return false;
            }
            savelogs("[Test item name] : check_excel_data/PASS ");
            //========== 
            // 呼叫 ScDataOrgBtn_Click 並手動傳入參數
            //bool boolValue = true;
            // 呼叫 ScDataOrgBtn_Click 並手動傳入參數
            ApOutputFormatBtn_Click(null, EventArgs.Empty);

            //==========
            savelogs("[Test item name] : check_all_outputFormatCsv");
            if (check_all_outputFormatCsv() == false)
            {
                boolValue = false;
                string msgg = "[A20N17] check_all_outputFormatCsv fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                // return false;
            }
            savelogs("[Test item name] : check_all_outputFormatCsv/PASS");

            if (strApx500PassFail.Equals("F"))
            {
                SetMsg("[A20N20]Apx500 test item fail...", UDFs.UDF.COLOR.FAIL);
                boolValue = false;
                string msgg = "[A20N20]Apx500 test item fail...";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

            }

            if (boolValue == false)
            {
                return false;
            }

            return true;
        }

        bool check_all_outputFormatCsv()
        {
            // @@@
            //  string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_pass.xlsx";


            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            // string filePath = @"D:\Dixie_AV_Bar_AP_Data\" + sn + ".xlsx";

            // A1_log_name = "D:\\logs\\" + "AV1-19IBOHVK-00002" + "_A1-MIC";
            // T5_log_name = "D:\\logs\\" + "2438AP0CHAJ8" + "_T5-AUT";

            // 假設 ExcelOutputPath 是路徑的變數，並且你要載入包含 "8L_Data" 關鍵字的 Excel 檔案
            string ExcelOutputPathA1 = @"D:\Dixie_AV_Bar_AP_Data\";
            string ExcelOutputPathT5 = @"D:\Dixie_8L\8L_test_result\";
            // string sn = "8L_Data";  // 關鍵字部分
            string[] files = null;

            if (A1T5station_flag.Equals("A1"))
            {
                //savelogs("[DEBUG]check_all_outputFormatCsv (1) ");
                files = Directory.GetFiles(ExcelOutputPathA1, "DIXIE_A1*.csv");
            }
            else if (A1T5station_flag.Equals("T5"))
            {
                // savelogs("[DEBUG]check_all_outputFormatCsv (2) ");
                //string[] files = Directory.GetFiles(ExcelOutputPath, "AV1*B*HVK*.txt");
                files = Directory.GetFiles(ExcelOutputPathT5, "DIXIE_T5*.csv");
            }
            else
            {
                // savelogs("[DEBUG]check_all_outputFormatCsv (3) ");
                SetMsg("nether A1 nor T5 station", UDFs.UDF.COLOR.FAIL);
                return false;
            }

            // 檢查是否有符合的檔案
            if (files.Length > 0)
            {
                // savelogs("[DEBUG]check_all_outputFormatCsv (4) ");
                // 用於存儲最新的檔案資訊
                string latestFileName = null;
                string latestFilePathName = null;

                //DateTime.MinValue     0001 - 01 - 01 00:00:00
                DateTime latestCreationTime = DateTime.MinValue; // 設為最小值以便開始比對

                // 迴圈處理所有找到的檔案
                foreach (string fileToOpen in files)
                {
                    // 建立 FileInfo 物件
                    FileInfo fileInfo = new FileInfo(fileToOpen);
                    // 獲取文件的最新Write時間
                    DateTime creationTime = fileInfo.LastWriteTime;

                    // 比較創建時間，保留最新的檔案
                    if (creationTime > latestCreationTime)
                    {
                        latestCreationTime = creationTime;

                        latestFilePathName = fileToOpen;
                        latestFileName = Path.GetFileName(fileToOpen);
                    }
                }

                // 如果找到創建時間最晚的檔案，打開並處理
                if (latestFileName != null)
                {
                    // savelogs("[DEBUG]check_all_outputFormatCsv (5) ");
                    if (A1T5station_flag.Equals("A1"))
                    {
                        //  savelogs("[DEBUG]check_all_outputFormatCsv (6) ");
                        // 使用方法
                        //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_pass.xlsx";
                        string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\" + latestFileName;
                        UploadFile(ftpUrl, latestFilePathName, ftpUsername, ftpPassword);
                        if (UploadFile_boolValue == false)
                        {
                            SetMsg("[A20N17] UploadFile fail - check apOutputDataFormat CSV", UDF.COLOR.FAIL);
                            return false;
                        }

                    }
                    else
                    {
                        // savelogs("[DEBUG]check_all_outputFormatCsv (7) ");
                        string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + latestFileName;
                        UploadFile(ftpUrl, latestFilePathName, ftpUsername, ftpPassword);
                        if (UploadFile_boolValue == false)
                        {
                            SetMsg("[A21N19] UploadFile fail - check scOutputDataFormat CSV", UDF.COLOR.FAIL);
                            return false;
                        }
                    }
                    return true;
                }
                else
                {
                    // savelogs("[DEBUG]check_all_outputFormatCsv (8) ");
                    if (A1T5station_flag.Equals("A1"))
                    {
                        SetMsg("[A20N17] latestFile is null", UDFs.UDF.COLOR.FAIL);
                    }
                    else
                    {
                        SetMsg("[A21N19] latestFile is null", UDFs.UDF.COLOR.FAIL);
                    }
                    return false;
                }


            }
            else
            {
                //  savelogs("[DEBUG]check_all_outputFormatCsv (9) ");
                if (A1T5station_flag.Equals("A1"))
                {
                    SetMsg("[A20N17] files.Length = 0  , 本地Log 沒有符合的檔案", UDFs.UDF.COLOR.FAIL);
                }
                else
                {
                    SetMsg("[A21N19] files.Length = 0  , 本地Log 沒有符合的檔案", UDFs.UDF.COLOR.FAIL);
                }
                return false;

            }


        }
        bool check_all_log(string boolPassStatus)
        {
            savelogs("[Test item name] : check_all_log");

            if (boolPassStatus.Equals("TEST_PASS"))
            {
                if (A1T5station_flag.Equals("A1"))
                {
                    System.IO.File.Copy(A1_log_name + ".txt", A1_log_name + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_OK" + ".txt");
                    System.IO.File.Delete(A1_log_name + ".txt");
                }
                else if (A1T5station_flag.Equals("T5"))
                {
                    System.IO.File.Copy(T5_log_name + ".txt", T5_log_name + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_OK" + ".txt");
                    System.IO.File.Delete(T5_log_name + ".txt");
                }
                else
                {
                    SetMsg("nether A1 nor T5 station", UDFs.UDF.COLOR.FAIL);
                    return false;
                }


            }
            else if (boolPassStatus.Equals("TEST_FAIL"))
            {
                if (A1T5station_flag.Equals("A1"))
                {
                    System.IO.File.Copy(A1_log_name + ".txt", A1_log_name + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_NG" + ".txt");
                    System.IO.File.Delete(A1_log_name + ".txt");
                }
                else if (A1T5station_flag.Equals("T5"))
                {
                    System.IO.File.Copy(T5_log_name + ".txt", T5_log_name + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_NG" + ".txt");
                    System.IO.File.Delete(T5_log_name + ".txt");
                }
                else
                {
                    SetMsg("nether A1 nor T5 station", UDFs.UDF.COLOR.FAIL);
                    return false;
                }

            }
            else
            {
                savelogs("boolPassStatus 參數錯誤");
                return false;
            }

            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            // string filePath = @"D:\Dixie_AV_Bar_AP_Data\" + sn + ".xlsx";

            // A1_log_name = "D:\\logs\\" + "AV1-19IBOHVK-00002" + "_A1-MIC";
            // T5_log_name = "D:\\logs\\" + "2438AP0CHAJ8" + "_T5-AUT";

            // 假設 ExcelOutputPath 是路徑的變數，並且你要載入包含 "8L_Data" 關鍵字的 Excel 檔案
            string ExcelOutputPath = @"D:\logs\";
            // string sn = "8L_Data";  // 關鍵字部分
            string[] files = null;

            if (A1T5station_flag.Equals("A1"))
            {
                files = Directory.GetFiles(ExcelOutputPath, "*A1-MIC*.txt");
            }
            else if (A1T5station_flag.Equals("T5"))
            {
                //string[] files = Directory.GetFiles(ExcelOutputPath, "AV1*B*HVK*.txt");
                files = Directory.GetFiles(ExcelOutputPath, "*T5-AUT*.txt");
            }
            else
            {
                SetMsg("nether A1 nor T5 station", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            // 檢查是否有符合的檔案
            if (files.Length > 0)
            {

                // 用於存儲最新的檔案資訊
                string latestFileName = null;
                string latestFilePathName = null;

                //DateTime.MinValue     0001 - 01 - 01 00:00:00
                DateTime latestCreationTime = DateTime.MinValue; // 設為最小值以便開始比對

                // 迴圈處理所有找到的檔案
                foreach (string fileToOpen in files)
                {
                    // 建立 FileInfo 物件
                    FileInfo fileInfo = new FileInfo(fileToOpen);
                    // 獲取文件的最新Write時間
                    DateTime creationTime = fileInfo.LastWriteTime;
                    if (fileToOpen.Contains("NG") || fileToOpen.Contains("OK"))
                    {
                        // 比較創建時間，保留最新的檔案
                        if (creationTime > latestCreationTime)
                        {
                            latestCreationTime = creationTime;

                            latestFilePathName = fileToOpen;
                            latestFileName = Path.GetFileName(fileToOpen);
                        }
                    }
                }

                // 如果找到創建時間最晚的檔案，打開並處理
                if (latestFileName != null)
                {
                    if (A1T5station_flag.Equals("A1"))
                    {
                        // 使用方法
                        //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_pass.xlsx";
                        string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Logs\" + latestFileName;
                        UploadFile(ftpUrl, latestFilePathName, ftpUsername, ftpPassword);
                        if (UploadFile_boolValue == false)
                        {
                            SetMsg("[A20N18] UploadFile fail - check A1-MIC Logs", UDF.COLOR.FAIL);
                            return false;
                        }

                    }
                    else
                    {
                        string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Logs\" + latestFileName;
                        UploadFile(ftpUrl, latestFilePathName, ftpUsername, ftpPassword);
                        if (UploadFile_boolValue == false)
                        {
                            SetMsg("[A21N20] UploadFile fail - check T5-AUT Logs", UDF.COLOR.FAIL);
                            return false;
                        }
                    }
                    return true;
                }
                else
                {
                    if (A1T5station_flag.Equals("A1"))
                    {
                        SetMsg("[A20N18] latestFile is null", UDFs.UDF.COLOR.FAIL);
                    }
                    else
                    {
                        SetMsg("[A21N20] latestFile is null", UDFs.UDF.COLOR.FAIL);
                    }
                    return false;
                }


            }
            else
            {

                if (A1T5station_flag.Equals("A1"))
                {
                    SetMsg("[A20N18] files.Length = 0  , 本地Log 沒有符合的檔案", UDFs.UDF.COLOR.FAIL);
                }
                else
                {
                    SetMsg("[A21N20] files.Length = 0  , 本地Log 沒有符合的檔案", UDFs.UDF.COLOR.FAIL);
                }
                return false;

            }


        }

        bool check_excel_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            string filePath = @"D:\Dixie_AV_Bar_AP_Data\" + sn + ".xlsx";

            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                MessageBox.Show(sn + ".xlsx not find");
                SetMsg("[A20N10] " + sn + ".xlsx not find", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            // 使用方法
            //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_pass.xlsx";
            string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_pass.xlsx";
            UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);

            if (UploadFile_boolValue == false)
            {
                SetMsg("[A20N10] UploadFile fail - check_excel_data", UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }
        bool check_soundcheck_excel_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            //string ExcelPath = ReadIniFile("TEST", "soundcheck_excel", GlobalConfig.sIniPath);
            //if (ExcelPath=="")
            //{
            //    MessageBox.Show("[TEST] [soundcheck_excel]路径未设定");
            //    return false;
            //}
            //string filePath = ExcelPath+@"\" + sn + ".xlsx";
            string filePath = @"D:\Dixie_8L\8L_test_result\8L_Data.xlsx";
            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N12] D:\Dixie_8L\8L_test_result\8L_Data.xlsx not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N12] D:\Dixie_8L\8L_test_result\8L_Data.xlsx not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Data_pass.xlsx";
                string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Data_pass.xlsx";
                UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);
            }

            filePath = @"D:\Dixie_8L\8L_test_result\8L_Spk_polarity.xlsx";
            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                //SetMsg(@"[A21N12] D:\Dixie_8L\8L_test_result\8L_Data.xlsx not find", UDFs.UDF.COLOR.FAIL);
                //return false;
                string msgg = @"[A21N12] D:\Dixie_8L\8L_test_result\8L_Spk_polarity.xlsx not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // 使用方法
                // ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Spk_polarity.xlsx";
                string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Spk_polarity.xlsx";
                UploadFile(ftpUrl, @"D:\Dixie_8L\8L_test_result\8L_Spk_polarity.xlsx", ftpUsername, ftpPassword);
            }

            filePath = @"D:\Dixie_8L\8L_test_result\8L_Result.xlsx";
            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                // SetMsg(@"[A21N12] D:\Dixie_8L\8L_test_result\8L_Result.xlsx not find", UDFs.UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N12] D:\Dixie_8L\8L_test_result\8L_Result.xlsx not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                // 使用方法
                //ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Result.xlsx";
                string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "_8L_Result.xlsx";
                UploadFile(ftpUrl, @"D:\Dixie_8L\8L_test_result\8L_Result.xlsx", ftpUsername, ftpPassword);
            }

            if (UploadFile_boolValue == false)
            {
                // SetMsg("[A21N12] UploadFile fail", UDF.COLOR.FAIL);
                // return false;
                string msgg = @"[A21N12] UploadFile fail - check_soundcheck_excel_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }

        bool check_soundcheck_excel_data_ng(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            //string ExcelPath = ReadIniFile("TEST", "soundcheck_excel", GlobalConfig.sIniPath);
            //if (ExcelPath == "")
            //{
            //    MessageBox.Show("[TEST] [soundcheck_excel]路径未设定");
            //    return false;
            //}
            //string filePath = ExcelPath + @"\" + sn + ".xlsx";
            string filePath = @"D:\Dixie_8L\8L_test_result\8L_Data.xlsx";
            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                MessageBox.Show(@"D:\Dixie_8L\8L_test_result\8L_Data.xlsx not find");
                SetMsg(@"[A21N6] D:\Dixie_8L\8L_test_result\8L_Data.xlsx not find", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            // 使用方法
            //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-T5-AUT/8L_test_result/" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "__8L_Data_ng.xlsx";
            string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\8L_test_result\" + sn + "_T5-AUT_" + sYMD + "_" + sHour + "__8L_Data_ng.xlsx";
            UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);

            if (UploadFile_boolValue == false)
            {
                SetMsg("[A21N6] UploadFile fail - check_soundcheck_excel_data_ng", UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }
        bool check_result_txt(string sn)
        {
            // textBoxPn.Text = "NA";
            string checkPassFail = "F";

            try
            {
                string filePath = "";

                if (A1T5station_flag.Contains("A1"))
                {
                    filePath = @"D:\Dixie AV bar test\Tonal\Tonal_output\result.txt";// 指定txt文件的路径
                }
                else
                {
                    filePath = @"D:\Dixie_8L\Tonal_noise\tonal_output\result.txt";// 指定txt文件的路径
                }

                //filePath = @"C:\Dixie_T5_optput\test\result.txt";

                using (StreamReader sr = new StreamReader(filePath)) // 创建一个StreamReader对象来读取文件
                {
                    string line;
                    while ((line = sr.ReadLine()) != null)// 一次读取一行，直到文件的末尾
                    {
                        // 打印每一行的内容
                        if (line.ToUpper() == "FAIL")
                        {
                            //textBoxPn.Text = line.ToUpper();

                            checkPassFail = "F";
                            break;

                        }
                        else if (line.ToUpper() == "PASS")
                        {
                            //textBoxPn.Text = line.ToUpper();

                            checkPassFail = "P";

                        }
                    }
                    /*
                    if ((line = sr.ReadToEnd()) == "")
                    {
                        checkPassFail = "F";
                    }*/
                }
            }
            catch (Exception e)
            {
                MessageBox.Show("读取文件出错：" + e.Message);
                if (A1T5station_flag.Contains("T5"))
                {
                    SetMsg(@"[A21] 读取文件出错：", UDFs.UDF.COLOR.FAIL);
                }
            }
            /*
            if (textBoxPn.Text == "NA" || textBoxPn.Text == "FAIL")
            {

                return false;
            }*/
            if (checkPassFail.Equals("F") == true)
                return false;

            return true;
        }
#if false
        bool check_retry_result_txt(string sn)
        {
            // textBoxPn.Text = "NA";
            string checkPassFail = "F";

            try
            {
                string filePath = "";

  
                    filePath = @"D:\Dixie_8L\Tonal_noise\tonal_output\retry_result.txt";// 指定txt文件的路径


                using (StreamReader sr = new StreamReader(filePath)) // 创建一个StreamReader对象来读取文件
                {
                    string line;
                    while ((line = sr.ReadLine()) != null)// 一次读取一行，直到文件的末尾
                    {
                        // 打印每一行的内容
                        if (line.Contains("Note")) // 如果行中包含 "Note"
                        {
                            noteLine = line; // 保存該行內容
                            savelogs("Tonal fail retry comment :" + noteLine);
                        }

                    }
                    /*
                    if ((line = sr.ReadToEnd()) == "")
                    {
                        checkPassFail = "F";
                    }*/
                }
            }
            catch (Exception e)
            {
                MessageBox.Show("读取文件出错：" + e.Message);
                if (A1T5station_flag.Contains("T5"))
                {
                    SetMsg(@"[A21] check_retry_result_txt 读取文件出错：", UDFs.UDF.COLOR.FAIL);
                }
            }
            /*
            if (textBoxPn.Text == "NA" || textBoxPn.Text == "FAIL")
            {

                return false;
            }*/
            if (checkPassFail.Equals("F") == true)
                return false;

            return true;
        }
#endif

        public void check_retry_result_txt(string filePath)
        {
            errotStatus = ""; // 初始化錯誤狀態
            //filePath = @"D:\Dixie_8L\Tonal_noise\tonal_output\retry_result.txt";// 指定txt文件的路径
            // 讀取文件內容
            string[] fileLines = System.IO.File.ReadAllLines(filePath);

            // 檢查文件是否為空或只包含空白行
            if (fileLines.Length == 0 || fileLines.All(string.IsNullOrWhiteSpace))
            {
                //errotStatus = "The file is empty or contains only whitespace.";
                savelogs("[A21]retry_result_txt is empty or contains only whitespace." + "\n\r");

            }

            // 如果文件至少有一行不是空白的，則認為是有效的
            //errotStatus = ""; // 清空錯誤狀態，因為文件通過了基本的有效性檢查

            //顯示retry_result.txt的所有內容
            foreach (string fileLine in fileLines)
            {
                if (fileLine != "")
                {
                    //SetMsg(fileLine + "\n\r", UDFs.UDF.COLOR.WORK2);
                    savelogs(fileLine + "\n\r");
                }
            }


        }
        bool check_excel_data_ng(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            string filePath = @"D:\Dixie_AV_Bar_AP_Data\" + sn + ".xlsx";

            if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
            {
                MessageBox.Show(sn + ".xlsx not find");
                SetMsg("[A20N4] " + sn + ".xlsx not find", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            //string ftpUrl = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ng.xlsx";
            string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ng.xlsx";
            UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);

            //string destinationXlsx = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ng.xlsx";

            //SetMsg("copy xlsx file to server,please wait ...", UDFs.UDF.COLOR.WORK);
            if (UploadFile_boolValue == false)
            {
                SetMsg("[A20N4] UploadFile fail - check_excel_data_ng", UDF.COLOR.FAIL);
                return false;
            }
            //File.Copy(sourceXlsx, destinationXlsx, true); // 如果目标文件已存在，则覆盖它
            //  if (insert_ap_excel_data_result(sn) == false)
            //  {
            //     return false;
            // }
            return true;
        }

        bool apOutputDataFormatKeyWordExcel()
        {
            // 假設 ExcelOutputPath 是路徑的變數，並且你要載入包含 "8L_Data" 關鍵字的 Excel 檔案
            string ExcelOutputPath = @"D:\Dixie_AV_Bar_AP_Data\";
            //string ExcelOutputPath = @"C:\Dixie_A1_optput\tmp result\";

            // string sn = "8L_Data";  // 關鍵字部分
            string[] files = Directory.GetFiles(ExcelOutputPath, "AV*.xlsx");
            //string[] files = Directory.GetFiles(ExcelOutputPath, "AV2*B*HVK*.xlsx");
            // 檢查是否有符合的檔案
            if (files.Length > 0)
            {
                // 初始化 Excel 應用程式
                var excelApp = new Excel.Application();

                //======================

                // 用於存儲最新的檔案資訊
                string latestFile = null;

                //DateTime.MinValue     0001 - 01 - 01 00:00:00
                DateTime latestCreationTime = DateTime.MinValue; // 設為最小值以便開始比對

                // 迴圈處理所有找到的檔案
                foreach (string fileToOpen in files)
                {
                    // 建立 FileInfo 物件
                    FileInfo fileInfo = new FileInfo(fileToOpen);
                    // 獲取文件的最新Write時間
                    DateTime creationTime = fileInfo.LastWriteTime;

                    // 比較創建時間，保留最新的檔案
                    if (creationTime > latestCreationTime)
                    {
                        latestCreationTime = creationTime;
                        latestFile = fileToOpen;
                    }
                }

                // 如果找到創建時間最晚的檔案，打開並處理
                if (latestFile != null)
                {
                    var workbook2 = excelApp.Workbooks.Open(latestFile);
                    insert_ap_excel_data_result_debug(workbook2);
                }


                //=======================


                // 完成所有檔案處理後，關閉 Excel 應用程式
                excelApp.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

                // 強制垃圾回收
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            else
            {
                //  Console.WriteLine("找不到包含關鍵字 '" + sn + "' 的 Excel 檔案。");
            }
            //=====
            return true;
        }
        bool insert_ap_excel_data_result_debug(Excel.Workbook workbook2)
        {
            string sn = "";
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            int row = 10;
            int col = 11;
            string str = string.Empty;
            var excelApp = new Excel.Application();
            string ExcelOutputPath = @"D:\Dixie_AV_Bar_AP_Data\";
            //string ExcelOutputPath = @"C:\Dixie_A1_optput\tmp result\";


            string ResultFile = ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv";

            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時

            //SetMsg("[debug](1)start", UDFs.UDF.COLOR.WORK);
            /* if (System.IO.File.Exists(ResultFile) == true)//查看文件是否存在
             {
                 File.Delete(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv");
             }*/
            //and then
            if (System.IO.File.Exists(ResultFile) == false)//查看文件是否存在
            {

                System.IO.File.Copy(@"D:\Dixie_AV_Bar_AP_Data\DIXIE_A1_SAMPLE.csv", ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv", true);
                // System.IO.File.Copy(@"C:\Dixie_A1_optput\tmp result\", ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv", true);
                /*
                using (var fs = File.Create(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv"))
                {
                    // 可在此添加內容到文件，若不需要可以留空
                }*/
            }
            excelApp.Visible = false;//true 是顯示  false 是不顯示

            // SetMsg("[debug](2)clone excel", UDFs.UDF.COLOR.WORK);

            //var workbook = excelApp.Workbooks.Open(ExcelOutputPath + @"tmp result\" + "DIXIE_A1_" + sYMD + ".csv");
            var workbook = excelApp.Workbooks.Open(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv");
            var worksheet = workbook.Worksheets[1];

            //var workbook2 = excelApp.Workbooks.Open(@"C:\Dixie_A1_optput\tmp result\AV1-16SB0HVK-00011_A1-MIC_20240921_194031_pass.xlsx");
            var worksheet2 = workbook2.Sheets["Summary"];
            //------------------     
            //紀錄INDEX STATUS的指針
            for (int i = 10; worksheet.Cells[i, 10].text != ""; i++)
            {
                row++;
            }//row = 11



            //====(load info)=========
            //col row
            worksheet.Cells[1][1] = "SeqNum";
            worksheet.Cells[2][1] = "Status";
            worksheet.Cells[3][1] = "Comment";
            worksheet.Cells[4][1] = "ErrorLine";
            worksheet.Cells[5][1] = "ErrorCode";
            worksheet.Cells[6][1] = "FailValue";
            worksheet.Cells[7][1] = "Test_Start_Time";
            worksheet.Cells[8][1] = "UnixTime";
            worksheet.Cells[9][1] = "DurationTime";
            worksheet.Cells[10][1] = "8L_SN";
            worksheet.Cells[11][1] = "8L_sn_lv";
            worksheet.Cells[12][1] = "fw_ver";
            //----
            //col row

            worksheet.Cells[2][2] = "T";
            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            //----
            worksheet.Cells[2][3] = "U";
            worksheet.Cells[2][4] = "L";
            worksheet.Cells[2][5] = "E";

            //----
            //col row
            worksheet.Cells[2][6] = "#S";
            worksheet.Cells[4][6] = "10.2.100.73";
            worksheet.Cells[6][6] = "SCRIPT_VER:V1.1.0";
            //----
            //col row
            worksheet.Cells[2][7] = "#P";
            worksheet.Cells[3][7] = @"D:\Dixie AV bar test\Mic\Dixie_A1_MIC_DVT1_20240829.atf";
            //----
            //col row
            worksheet.Cells[2][8] = "#B";
            worksheet.Cells[3][8] = "VC";
            worksheet.Cells[4][8] = "DIXIE";
            worksheet.Cells[5][8] = "A1";
            //STEP(PB2)
            worksheet.Cells[6][8] = "MP";
            worksheet.Cells[7][8] = "AMTRAN_VN";
            //-------

            //col row
            worksheet.Cells[2][9] = "#D";
            worksheet.Cells[3][9] = "Edmond Lai";//"default owner";
            worksheet.Cells[4][9] = "21/01/2025 14:14";
            worksheet.Cells[5][9] = "Released";
            worksheet.Cells[6][9] = "8";


            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            //worksheet.Cells[4][2] = "MAC add: XXXX";
            //Test_Start_Time	UnixTime	DurationTime	8L_SN  fw_ver
            //worksheet.Cells[7][4] = DateTime.Now.ToString();
            // worksheet.Cells[8][4] = DateTimeOffset.UtcNow.ToString();
            // worksheet.Cells[9][4] = "DurationTime";
            //   sn = textBoxSn.Text;
            //sn = SDriverX.g_modelInfo.sSn;
            sn = workbook2.Name;
            // worksheet.Cells[10][4] = sn;

            //worksheet.Cells[12][4] = "001_20240823_122905";
            //111.11.11.111	ff80::5e7:82fe:bc1:6f50%11	SCRIPT_VER:20220523
            // worksheet.Cells[4][6] = "111.11.11.111";
            //worksheet.Cells[5][6] = "ff80::5e7:82fe:bc1:6f50%11";

            //Test script filename (D:\st_8l_iq\IQ_v5_st.tps)
            //worksheet.Cells[3][7] = "D:\\st_8l_iq\\IQ_v5_st.tp";

            //default owner	date Default Version
            //Chloe Liao	1/3/2023 09:27  4th


            //no.
            worksheet.Cells[1][row] = (row - 9).ToString();
            // Pass/Fail
            worksheet.Cells[2][row] = "P";

            strApx500PassFail = "P";

            //Test_Start_Time
            worksheet.Cells[7][row] = DateTime.Now.ToString("HH:mm:ss"); //("yyyy/MM/dd HH:mm:ss");
            //UnixTime
            worksheet.Cells[8][row] = DateTimeOffset.Now.ToString();
            //	DurationTime
            // worksheet.Cells[9][row] = "DurationTime";
            //	8L_SN	
            worksheet.Cells[10][row] = sn;
            //	8L_sn_lv	
            worksheet.Cells[11][row] = "AV";
            //fw_ver
            //worksheet.Cells[12][row] = "005_20241031_121314";
            worksheet.Cells[12][row] = dixieFwVer;

            //---------------------------------

            int col2 = 1;//列
            col = 13;//列
            int row2 = 1;
            //row = 11;//行



            //[ex A1] A:col  1:row 
            //A1->A2->B2->A3
            //6mic_Freuency Response -> Smooth_Channel_tx(1)_Passed Lower Limit
            //A1->A2->C2->A3
            //6mic_Freuency Response -> Smooth_Channel_tx(1)_Passed Upper Limit

            //---------------------------
            // 設定要搜尋的部分字串
            // string targetSubstring = "Summary: ";

            // 遍歷工作表的單元格範圍（假設範圍為 A1 到 D10）
            //Excel.Range range = worksheet.Range["A1", "C380"];

            // 遍歷工作表的所有已使用的單元格範圍
            //Excel.Range usedRange = worksheet.UsedRange;
            //----------------------------
            int cntExcelDetect = 0;

            //----
            //for test
            // using Excel = Microsoft.Office.Interop.Excel;
#if false
            List<string[]> excelData = new List<string[]>();
            //var worksheet2 = workbook2.Sheets["Summary"];
            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["Summary"].UsedRange;
            int totalRows = usedRange.Rows.Count;

            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[usedRange.Columns.Count];
                for (int j = 1; j <= usedRange.Columns.Count; j++)
                {
                    rowData[j - 1] = worksheet2.Cells[i, j].Text;
                }
                excelData.Add(rowData);
            }
#else
            // SetMsg("[debug](3)偵測excel資料", UDFs.UDF.COLOR.WORK);
            List<string[]> excelData = new List<string[]>();

            // 確保 workbook2 和表格 "Summary" 存在
            if (workbook2 == null)
            {
                errotStatus = "Workbook is null.";
                return false;
            }

            // SetMsg("[debug](4)預讀取整個表格的所有資料至本地變數", UDFs.UDF.COLOR.WORK);
            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["Summary"].UsedRange;

            // 檢查表格的 UsedRange 是否有效
            if (usedRange == null || usedRange.Rows.Count == 0 || usedRange.Columns.Count == 0)
            {
                errotStatus = "Used range is empty or invalid.";
                return false;
            }
            int totalRows = usedRange.Rows.Count;
            int totalColumns = usedRange.Columns.Count;

            // 使用批量讀取方法將資料一次性讀取進陣列
            object[,] allData = usedRange.Value2; // 使用 Value2 來獲取原始值，速度會快很多

            if (allData == null)
            {
                errotStatus = "Failed to read data from the worksheet.";
                return false;
            }
            // SetMsg("[debug](5)將資料讀入內存", UDFs.UDF.COLOR.WORK);
            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[totalColumns];
                for (int j = 1; j <= totalColumns; j++)
                {
                    // 防止 allData 中的資料為 null，並將 object 轉換為 string
                    object cellValue = allData[i, j];
                    rowData[j - 1] = cellValue?.ToString() ?? string.Empty; // 若值為 null，則存入空字符串
                }
                excelData.Add(rowData);
            }
            // SetMsg("[debug](6)確保 excelData 有效", UDFs.UDF.COLOR.WORK);
            // 確保 excelData 有效
            if (excelData.Count == 0)
            {
                errotStatus = "No data was added to excelData.";
                return false;
            }

#endif
            int row_t2_tmp = 0;
            int row_t2 = 0;

            string modifiedValueIndex = "";
            string mergeValue1Index = "";
            string mergeValue2Index = "";
            string mergeValue3Index = "";
            string mergeValue4Index = "";

            string[] mergeValue1IndexStatus = new string[40];
            for (int i = 0; i < 40; i++)
            {
                mergeValue1IndexStatus[i] = "";
            }
            bool ErrorCodefalg = true;

            int[] detectLostDataCnt = new int[3];
            int[] detectLostDataCnt2 = new int[3];

            string[] boolDetectLostData = new string[3];

            for (int i = 0; i < 3; i++)//inital 0
            {
                detectLostDataCnt[i] = 0;
                detectLostDataCnt2[i] = 0;

                boolDetectLostData[i] = "begin";
            }
            // SetMsg("[debug](7)使用 foreach 處理已讀取的資料", UDFs.UDF.COLOR.WORK);
            //System.Threading.Thread.Sleep(500);

            // 使用 foreach 處理已讀取的資料
            foreach (var col_t2 in excelData)
            {
                for (int i = 0; i < 40; i++)
                {
                    mergeValue1IndexStatus[i] = "";
                }

                //string cellText = col_t2[0]; // 相當於 A 列
                string cellText = col_t2.Length > 0 ? col_t2[0] : ""; // 相當於 A 列
                row_t2_tmp++;
                row_t2 = row_t2_tmp - 1;


                // 檢查字串是否包含 "Summary: "
                if (!string.IsNullOrEmpty(cellText) && cellText.Contains("Summary: "))
                {
                    cntExcelDetect = 0;
                    //  SetMsg("[debug](7.1)檢查字串是否包含 \"Summary: ", UDFs.UDF.COLOR.WORK);

                    // 防止 row_t2 超出 excelData 的範圍
                    // if (row_t2 + 1 < excelData.Count && row_t2 + 2 < excelData.Count)

                    //System.Threading.Thread.Sleep(500);
                    //========[INDEX]=====
                    // 提取並處理單元格值
                    //modifiedValueIndex = cellText.Replace("Summary: ", "").Trim();
                    //src-A2->B2
                    mergeValue1Index = excelData[row_t2 + 1][0];
                    mergeValue2Index = excelData[row_t2 + 1][1];
                    //src-C2
                    mergeValue4Index = excelData[row_t2 + 1][2];
                    //src-A3
                    mergeValue3Index = excelData[row_t2 + 2][0];

                    string statusCell2 = "";
                    string statusCell3 = "";
                    int cntt2 = 0;
                    // 處理 =====[INDEX STATUS]========
                    // for (int j = 0; j < 16; j++)
                    for (int j = 0; j < 18; j++)
                    {
                        //防呆
                        //if (row_t2 + 1 + j >= excelData.Count - 1)
                        if (row_t2 + 1 + j >= excelData.Count)
                            break;

                        statusCell2 = excelData[row_t2 + 1 + j][1]; // B 
                        statusCell3 = excelData[row_t2 + 1 + j][2]; // C 

                        if (statusCell2 == "" || statusCell3 == "")
                        {
                            break;
                        }


                        if (statusCell2.Equals("N/A"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "N/A";
                            // strApx500PassFail = "T";

                        }
                        else if (statusCell2.Equals("Passed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "TRUE";
                            //strApx500PassFail = "T";

                        }
                        //else if (statusCell2.Equals("FAIL"))
                        else if (statusCell2.Equals("Failed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "FALSE";

                            // Pass/Fail
                            worksheet.Cells[2][row] = "F";

                            strApx500PassFail = "F";


                        }


                        if (statusCell3.Equals("N/A"))
                        {
                            mergeValue1IndexStatus[2 * cntt2 + 1] = "N/A";
                            cntt2++;
                            // strApx500PassFail = "T";
                        }
                        else if (statusCell3.Equals("Passed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2 + 1] = "TRUE";
                            cntt2++;
                            //strApx500PassFail = "T";
                        }
                        //else if (statusCell3.Equals("FAIL"))
                        else if (statusCell3.Equals("Failed"))
                        {

                            mergeValue1IndexStatus[2 * cntt2 + 1] = "FALSE";
                            // Pass/Fail 
                            worksheet.Cells[2][row] = "F";

                            strApx500PassFail = "F";


                            cntt2++;
                        }

                    }



                    if (!mergeValue1Index.Contains("Summary: "))
                    {
                        //=== 更新 [INDEX]=====
                        // worksheet.Cells[col][1] = $"{modifiedValueIndex}_{mergeValue1Index}_{mergeValue3Index}_{mergeValue2Index}";

                        // worksheet.Cells[col + 1][ 1] = $"{modifiedValueIndex}_{mergeValue1Index}_{mergeValue3Index}_{mergeValue4Index}";

                        //=== 更新 [INDEX STATUS]=====
                        //  worksheet.Cells[col][4] = mergeValue1IndexStatus[cntExcelDetect];
                        //  worksheet.Cells[col + 1][4] = mergeValue1IndexStatus[cntExcelDetect + 1];
                        while (!string.IsNullOrEmpty(mergeValue1IndexStatus[cntExcelDetect]))
                        {

                            // 更新行
                            worksheet.Cells[col][row] = mergeValue1IndexStatus[cntExcelDetect];//@@@
                            worksheet.Cells[col + 1][row] = mergeValue1IndexStatus[cntExcelDetect + 1];
                            if (worksheet.Cells[col][row].text == "FALSE")//@@@
                            {

                                if (ErrorCodefalg == true)
                                {
                                    ErrorCodefalg = false;
                                    //E10 error code
                                    //worksheet.Cells[5][row] = "A21";
                                    //C10 comment
                                    //worksheet.Cells[3][row] = "AUDIO AP raw data test fail";

                                    //E10 error code
                                    worksheet.Cells[5][row] = worksheet.Cells[col][5];
                                    //C10 comment
                                    worksheet.Cells[3][row] = worksheet.Cells[col][1];
                                }
                            }
                            else if (worksheet.Cells[col + 1][row].text == "FALSE")
                            {


                                if (ErrorCodefalg == true)//@@@
                                {
                                    ErrorCodefalg = false;
                                    //E10 error code
                                    //worksheet.Cells[5][row] = "A21";
                                    //C10 comment
                                    //worksheet.Cells[3][row] = "AUDIO AP raw data test fail";

                                    //E10 error code
                                    worksheet.Cells[5][row] = worksheet.Cells[col + 1][5];
                                    //C10 comment
                                    worksheet.Cells[3][row] = worksheet.Cells[col + 1][1];
                                }
                            }

                            col += 2;
                            cntExcelDetect += 2;

                        }

                        for (int i = 0; i < 40; i++)
                        {
                            mergeValue1IndexStatus[i] = "";
                        }

                    }



                }
                else
                {
                    // 如果這不是我們要找的 "Summary: " 行，則可以跳過
                    continue;
                }

            }
            //====================
            /*
            //col row
            worksheet.Cells[397][1] = "Tonal Noise";
            worksheet.Cells[397][3] = "TRUE";
            worksheet.Cells[397][4] = "TRUE";
            worksheet.Cells[397][5] = "A385";

            worksheet.Cells[397][row] = "TRUE";
            */
            //===========================

            //SetMsg("[debug](13)end", UDFs.UDF.COLOR.WORK);
            // 停止計時
            stopwatch.Stop();
            //duration : 程式的執行時間 
            //I10 I11 I12 ....
            worksheet.Cells[9][row] = stopwatch.ElapsedMilliseconds.ToString();

            workbook.Save();
            //workbook.SaveAs(ResultFile);
            //workbook.Close(false);

            workbook.Close(true);
            workbook2.Close(false);  // false 表示不儲存變更
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook2);

            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet2);
            excelApp.Quit();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

            // 強制垃圾回收
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();

            return true;

        }
        bool T5_insert_ap_excel_data_result_debug(Excel.Workbook workbook2)
        { //@@@@@
            string sn = "";
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            int row = 10;
            int col = 11;
            string str = string.Empty;
            var excelApp = new Excel.Application();
            //string ExcelOutputPath = @"D:\Dixie_AV_Bar_AP_Data\"; @@@
            // string ExcelOutputPath = @"C:\Dixie_A1_optput\tmp result\";
            string ExcelOutputPath = @"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\";
            // string ResultFile = ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv";

            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時
            /*
            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
            {
                strApx500PassFail = "P";
            }
            */
            //SetMsg("[debug](1)start", UDFs.UDF.COLOR.WORK);
            /* if (System.IO.File.Exists(ResultFile) == true)//查看文件是否存在
             {
                 File.Delete(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv");
             }*/
            //and then

            //if (System.IO.File.Exists(ResultFile) == false)//查看文件是否存在
            //{

            //  System.IO.File.Copy(@"D:\Dixie_AV_Bar_AP_Data\DIXIE_A1_SAMPLE.csv", ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv", true);

            /*
            using (var fs = File.Create(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv"))
            {
                // 可在此添加內容到文件，若不需要可以留空
            }*/
            //}
            excelApp.Visible = false;//true 是顯示  false 是不顯示

            // SetMsg("[debug](2)clone excel", UDFs.UDF.COLOR.WORK);

            //var workbook = excelApp.Workbooks.Open(ExcelOutputPath + @"tmp result\" + "DIXIE_A1_" + sYMD + ".csv");
            // var workbook = excelApp.Workbooks.Open(ExcelOutputPath + "DIXIE_A1_" + sYMD + ".csv");
            //var worksheet = workbook.Worksheets[1];

            //var workbook2 = excelApp.Workbooks.Open(@"C:\Dixie_A1_optput\tmp result\AV1-16SB0HVK-00011_A1-MIC_20240921_194031_pass.xlsx");
            var worksheet2 = workbook2.Sheets["Summary"];
            //------------------     
            //紀錄INDEX STATUS的指針
            //for (int i = 10; worksheet.Cells[i, 10].text != ""; i++)
            //{
            //  row++;
            // }//row = 11



            //====(load info)=========
            //col row
            /*
            worksheet.Cells[1][1] = "SeqNum";
            worksheet.Cells[2][1] = "Status";
            worksheet.Cells[3][1] = "Comment";
            worksheet.Cells[4][1] = "ErrorLine";
            worksheet.Cells[5][1] = "ErrorCode";
            worksheet.Cells[6][1] = "FailValue";
            worksheet.Cells[7][1] = "Test_Start_Time";
            worksheet.Cells[8][1] = "UnixTime";
            worksheet.Cells[9][1] = "DurationTime";
            worksheet.Cells[10][1] = "8L_SN";
            worksheet.Cells[11][1] = "8L_sn_lv";
            worksheet.Cells[12][1] = "fw_ver";
            */
            //----
            //col row
            /*
            worksheet.Cells[2][2] = "T";
            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            //----
            worksheet.Cells[2][3] = "U";
            worksheet.Cells[2][4] = "L";
            worksheet.Cells[2][5] = "E";

            //----
            //col row
            worksheet.Cells[2][6] = "#S";
            worksheet.Cells[4][6] = "10.2.100.73";
            worksheet.Cells[6][6] = "SCRIPT_VER:V1.0.8";
            //----
            //col row
            worksheet.Cells[2][7] = "#P";
            worksheet.Cells[3][7] = @"D:\Dixie AV bar test\Mic\Dixie_A1_MIC_DVT1_20240829.atf";
            //----
            //col row
            worksheet.Cells[2][8] = "#B";
            worksheet.Cells[3][8] = "VC";
            worksheet.Cells[4][8] = "DIXIE";
            worksheet.Cells[5][8] = "A1";
            //STEP(PB2)
            worksheet.Cells[6][8] = "PB2";
            worksheet.Cells[7][8] = "AMTRAN_VN";
            //-------

            //col row
            worksheet.Cells[2][9] = "#D";
            worksheet.Cells[3][9] = "Edmond Lai";//"default owner";
            worksheet.Cells[4][9] = "15/11/2024 19:20";
            worksheet.Cells[5][9] = "Released";
            worksheet.Cells[6][9] = "5";
            */

            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            //worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            //worksheet.Cells[4][2] = "MAC add: XXXX";
            //Test_Start_Time	UnixTime	DurationTime	8L_SN  fw_ver
            //worksheet.Cells[7][4] = DateTime.Now.ToString();
            // worksheet.Cells[8][4] = DateTimeOffset.UtcNow.ToString();
            // worksheet.Cells[9][4] = "DurationTime";
            //   sn = textBoxSn.Text;
            //sn = SDriverX.g_modelInfo.sSn;
            sn = workbook2.Name;
            // worksheet.Cells[10][4] = sn;

            //worksheet.Cells[12][4] = "001_20240823_122905";
            //111.11.11.111	ff80::5e7:82fe:bc1:6f50%11	SCRIPT_VER:20220523
            // worksheet.Cells[4][6] = "111.11.11.111";
            //worksheet.Cells[5][6] = "ff80::5e7:82fe:bc1:6f50%11";

            //Test script filename (D:\st_8l_iq\IQ_v5_st.tps)
            //worksheet.Cells[3][7] = "D:\\st_8l_iq\\IQ_v5_st.tp";

            //default owner	date Default Version
            //Chloe Liao	1/3/2023 09:27  4th

            /*
            //no.
            worksheet.Cells[1][row] = (row - 9).ToString();
            // Pass/Fail
            worksheet.Cells[2][row] = "P";
            strApx500PassFail = "P";
            //Test_Start_Time
            worksheet.Cells[7][row] = DateTime.Now.ToString("HH:mm:ss"); //("yyyy/MM/dd HH:mm:ss");
            //UnixTime
            worksheet.Cells[8][row] = DateTimeOffset.Now.ToString();
            //	DurationTime
            // worksheet.Cells[9][row] = "DurationTime";
            //	8L_SN	
            worksheet.Cells[10][row] = sn;
            //	8L_sn_lv	
            worksheet.Cells[11][row] = "AV";
            //fw_ver
            //worksheet.Cells[12][row] = "005_20241031_121314";
            worksheet.Cells[12][row] = dixieFwVer;
            */
            //---------------------------------

            int col2 = 1;//列
            col = 13;//列
            int row2 = 1;
            //row = 11;//行



            //[ex A1] A:col  1:row 
            //A1->A2->B2->A3
            //6mic_Freuency Response -> Smooth_Channel_tx(1)_Passed Lower Limit
            //A1->A2->C2->A3
            //6mic_Freuency Response -> Smooth_Channel_tx(1)_Passed Upper Limit

            //---------------------------
            // 設定要搜尋的部分字串
            // string targetSubstring = "Summary: ";

            // 遍歷工作表的單元格範圍（假設範圍為 A1 到 D10）
            //Excel.Range range = worksheet.Range["A1", "C380"];

            // 遍歷工作表的所有已使用的單元格範圍
            //Excel.Range usedRange = worksheet.UsedRange;
            //----------------------------
            int cntExcelDetect = 0;

            //----
            //for test
            // using Excel = Microsoft.Office.Interop.Excel;
#if false
            List<string[]> excelData = new List<string[]>();
            //var worksheet2 = workbook2.Sheets["Summary"];
            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["Summary"].UsedRange;
            int totalRows = usedRange.Rows.Count;

            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[usedRange.Columns.Count];
                for (int j = 1; j <= usedRange.Columns.Count; j++)
                {
                    rowData[j - 1] = worksheet2.Cells[i, j].Text;
                }
                excelData.Add(rowData);
            }
#else
            // SetMsg("[debug](3)偵測excel資料", UDFs.UDF.COLOR.WORK);
            List<string[]> excelData = new List<string[]>();

            // 確保 workbook2 和表格 "Summary" 存在
            if (workbook2 == null)
            {
                errotStatus = "Workbook is null.";
                return false;
            }

            // SetMsg("[debug](4)預讀取整個表格的所有資料至本地變數", UDFs.UDF.COLOR.WORK);
            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["Summary"].UsedRange;

            // 檢查表格的 UsedRange 是否有效
            if (usedRange == null || usedRange.Rows.Count == 0 || usedRange.Columns.Count == 0)
            {
                errotStatus = "Used range is empty or invalid.";
                return false;
            }
            int totalRows = usedRange.Rows.Count;
            int totalColumns = usedRange.Columns.Count;

            // 使用批量讀取方法將資料一次性讀取進陣列
            object[,] allData = usedRange.Value2; // 使用 Value2 來獲取原始值，速度會快很多

            if (allData == null)
            {
                errotStatus = "Failed to read data from the worksheet.";
                return false;
            }
            // SetMsg("[debug](5)將資料讀入內存", UDFs.UDF.COLOR.WORK);
            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[totalColumns];
                for (int j = 1; j <= totalColumns; j++)
                {
                    // 防止 allData 中的資料為 null，並將 object 轉換為 string
                    object cellValue = allData[i, j];
                    rowData[j - 1] = cellValue?.ToString() ?? string.Empty; // 若值為 null，則存入空字符串
                }
                excelData.Add(rowData);
            }
            // SetMsg("[debug](6)確保 excelData 有效", UDFs.UDF.COLOR.WORK);
            // 確保 excelData 有效
            if (excelData.Count == 0)
            {
                errotStatus = "No data was added to excelData.";
                return false;
            }

#endif
            int row_t2_tmp = 0;
            int row_t2 = 0;

            string modifiedValueIndex = "";
            string mergeValue1Index = "";
            string mergeValue2Index = "";
            string mergeValue3Index = "";
            string mergeValue4Index = "";

            string[] mergeValue1IndexStatus = new string[40];
            for (int i = 0; i < 40; i++)
            {
                mergeValue1IndexStatus[i] = "";
            }
            bool ErrorCodefalg = true;

            int[] detectLostDataCnt = new int[3];
            int[] detectLostDataCnt2 = new int[3];

            string[] boolDetectLostData = new string[3];

            for (int i = 0; i < 3; i++)//inital 0
            {
                detectLostDataCnt[i] = 0;
                detectLostDataCnt2[i] = 0;

                boolDetectLostData[i] = "begin";
            }
            // SetMsg("[debug](7)使用 foreach 處理已讀取的資料", UDFs.UDF.COLOR.WORK);
            //System.Threading.Thread.Sleep(500);

            // 使用 foreach 處理已讀取的資料
            foreach (var col_t2 in excelData)
            {
                for (int i = 0; i < 40; i++)
                {
                    mergeValue1IndexStatus[i] = "";
                }

                //string cellText = col_t2[0]; // 相當於 A 列
                string cellText = col_t2.Length > 0 ? col_t2[0] : ""; // 相當於 A 列
                row_t2_tmp++;
                row_t2 = row_t2_tmp - 1;


                // 檢查字串是否包含 "Summary: "
                if (!string.IsNullOrEmpty(cellText) && cellText.Contains("Summary: "))
                {
                    cntExcelDetect = 0;
                    //  SetMsg("[debug](7.1)檢查字串是否包含 \"Summary: ", UDFs.UDF.COLOR.WORK);

                    // 防止 row_t2 超出 excelData 的範圍
                    // if (row_t2 + 1 < excelData.Count && row_t2 + 2 < excelData.Count)

                    //System.Threading.Thread.Sleep(500);
                    //========[INDEX]=====
                    // 提取並處理單元格值
                    //modifiedValueIndex = cellText.Replace("Summary: ", "").Trim();
                    //src-A2->B2
                    mergeValue1Index = excelData[row_t2 + 1][0];
                    mergeValue2Index = excelData[row_t2 + 1][1];
                    //src-C2
                    mergeValue4Index = excelData[row_t2 + 1][2];
                    //src-A3
                    mergeValue3Index = excelData[row_t2 + 2][0];

                    string statusCell2 = "";
                    string statusCell3 = "";
                    int cntt2 = 0;
                    // 處理 =====[INDEX STATUS]========
                    // for (int j = 0; j < 16; j++)
                    for (int j = 0; j < 18; j++)
                    {
                        //防呆
                        //if (row_t2 + 1 + j >= excelData.Count - 1)
                        if (row_t2 + 1 + j >= excelData.Count)
                            break;

                        statusCell2 = excelData[row_t2 + 1 + j][1]; // B 
                        statusCell3 = excelData[row_t2 + 1 + j][2]; // C 

                        if (statusCell2 == "" || statusCell3 == "")
                        {
                            break;
                        }


                        if (statusCell2.Equals("N/A"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "N/A";
                            // strApx500PassFail = "T";

                        }
                        else if (statusCell2.Equals("Passed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "TRUE";
                            //strApx500PassFail = "T";

                        }
                        //else if (statusCell2.Equals("FAIL"))
                        else if (statusCell2.Equals("Failed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2] = "FALSE";

                            // Pass/Fail
                            // worksheet.Cells[2][row] = "F";
                            /*
                            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
                            {
                                strApx500PassFail = "F";
                            }
                            */

                        }


                        if (statusCell3.Equals("N/A"))
                        {
                            mergeValue1IndexStatus[2 * cntt2 + 1] = "N/A";
                            cntt2++;
                            // strApx500PassFail = "T";
                        }
                        else if (statusCell3.Equals("Passed"))
                        {
                            mergeValue1IndexStatus[2 * cntt2 + 1] = "TRUE";
                            cntt2++;
                            //strApx500PassFail = "T";
                        }
                        //else if (statusCell3.Equals("FAIL"))
                        else if (statusCell3.Equals("Failed"))
                        {

                            mergeValue1IndexStatus[2 * cntt2 + 1] = "FALSE";
                            // Pass/Fail 
                            // worksheet.Cells[2][row] = "F";
                            /*
                            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
                            {
                                strApx500PassFail = "F";
                            }
                            */

                            cntt2++;
                        }

                    }



                    if (!mergeValue1Index.Contains("Summary: "))
                    {
                        //=== 更新 [INDEX]=====
                        // worksheet.Cells[col][1] = $"{modifiedValueIndex}_{mergeValue1Index}_{mergeValue3Index}_{mergeValue2Index}";

                        // worksheet.Cells[col + 1][ 1] = $"{modifiedValueIndex}_{mergeValue1Index}_{mergeValue3Index}_{mergeValue4Index}";

                        //=== 更新 [INDEX STATUS]=====
                        //  worksheet.Cells[col][4] = mergeValue1IndexStatus[cntExcelDetect];
                        //  worksheet.Cells[col + 1][4] = mergeValue1IndexStatus[cntExcelDetect + 1];
                        while (!string.IsNullOrEmpty(mergeValue1IndexStatus[cntExcelDetect]))
                        {

                            // 更新行
                            // worksheet.Cells[col][row] = mergeValue1IndexStatus[cntExcelDetect];//@@@
                            // worksheet.Cells[col + 1][row] = mergeValue1IndexStatus[cntExcelDetect + 1];
                            /*
                             if (worksheet.Cells[col][row].text == "FALSE")//@@@
                             {

                                 if (ErrorCodefalg == true)
                                 {
                                     ErrorCodefalg = false;
                                     //E10 error code
                                     //worksheet.Cells[5][row] = "A21";
                                     //C10 comment
                                     //worksheet.Cells[3][row] = "AUDIO AP raw data test fail";

                                     //E10 error code
                                     worksheet.Cells[5][row] = worksheet.Cells[col][5];
                                     //C10 comment
                                     worksheet.Cells[3][row] = worksheet.Cells[col][1];
                                 }
                             }
                             else if (worksheet.Cells[col + 1][row].text == "FALSE")
                             {


                                 if (ErrorCodefalg == true)//@@@
                                 {
                                     ErrorCodefalg = false;
                                     //E10 error code
                                     //worksheet.Cells[5][row] = "A21";
                                     //C10 comment
                                     //worksheet.Cells[3][row] = "AUDIO AP raw data test fail";

                                     //E10 error code
                                     worksheet.Cells[5][row] = worksheet.Cells[col + 1][5];
                                     //C10 comment
                                     worksheet.Cells[3][row] = worksheet.Cells[col + 1][1];
                                 }
                             }
                            */
                            col += 2;
                            cntExcelDetect += 2;

                        }

                        for (int i = 0; i < 40; i++)
                        {
                            mergeValue1IndexStatus[i] = "";
                        }

                    }



                }
                else
                {
                    // 如果這不是我們要找的 "Summary: " 行，則可以跳過
                    continue;
                }

            }
            //====================

            //col row
            /*
            worksheet.Cells[397][1] = "Tonal Noise";
            worksheet.Cells[397][3] = "TRUE";
            worksheet.Cells[397][4] = "TRUE";
            worksheet.Cells[397][5] = "A385";
            */
            //if(boolTonalNoiseA1 ==false)
            //{
            // worksheet.Cells[397][row] = "FALSE";
            //}
            //else
            //{
            // worksheet.Cells[397][row] = "TRUE";
            //}
            //===========================

            //SetMsg("[debug](13)end", UDFs.UDF.COLOR.WORK);
            // 停止計時
            stopwatch.Stop();
            //duration : 程式的執行時間 
            //I10 I11 I12 ....
            // worksheet.Cells[9][row] = stopwatch.ElapsedMilliseconds.ToString();

            //  workbook.Save();
            //workbook.SaveAs(ResultFile);
            //workbook.Close(false);

            //  workbook.Close(true);
            workbook2.Close(false);  // false 表示不儲存變更
                                     // System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook2);

            // System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet2);
            excelApp.Quit();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

            // 強制垃圾回收
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();

            return true;

        }
        bool detectLostDataFrequency(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");

            string str = string.Empty;
            var excelApp = new Excel.Application();

            string ExcelOutputPathSn = @"D:\Dixie_AV_Bar_AP_Data\";
            //[DEBUG]
            //string ExcelOutputPathSn = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            //sn = "AV1XBXHVKX_XH-0003_01";
            //======

            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時


            excelApp.Visible = false;//true 是顯示  false 是不顯示


            var workbook2 = excelApp.Workbooks.Open(ExcelOutputPathSn + sn + ".xlsx");
            //var worksheet2 = workbook2.Sheets["Summary"];


            sn = SDriverX.g_modelInfo.sSn;


            //SetMsg("[debug](3)偵測excel資料", UDFs.UDF.COLOR.WORK);
            List<string[]> excelData = new List<string[]>();

            // 確保 workbook2 和表格 "Summary" 存在
            if (workbook2 == null)
            {
                errotStatus = "[LostData](1)Workbook is null.";
                return false;
            }
            Excel.Worksheet summarySheet = null;
            try
            {
                summarySheet = workbook2.Sheets["Summary"];
            }
            catch
            {
                errotStatus = "[LostData](2)Worksheet 'Summary' not found.";
                return false;
            }

            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["Summary"].UsedRange;

            // 檢查表格的 UsedRange 是否有效
            if (usedRange == null || usedRange.Rows.Count == 0 || usedRange.Columns.Count == 0)
            {
                errotStatus = "[LostData](3)Used range is empty or invalid.";
                return false;
            }
            int totalRows = usedRange.Rows.Count;
            int totalColumns = usedRange.Columns.Count;

            // 使用批量讀取方法將資料一次性讀取進陣列
            object[,] allData = usedRange.Value2; // 使用 Value2 來獲取原始值，速度會快很多

            if (allData == null)
            {
                errotStatus = "[LostData](4)Failed to read data from the worksheet.";
                return false;
            }
            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[totalColumns];
                for (int j = 1; j <= totalColumns; j++)
                {
                    // 防止 allData 中的資料為 null，並將 object 轉換為 string
                    object cellValue = allData[i, j];
                    rowData[j - 1] = cellValue?.ToString() ?? string.Empty; // 若值為 null，則存入空字符串
                }
                excelData.Add(rowData);
            }
            // 確保 excelData 有效
            if (excelData.Count == 0)
            {
                errotStatus = "[LostData](5)No data was added to excelData.";
                return false;
            }


            string[] mergeValue1IndexStatus = new string[40];//32
            for (int i = 0; i < 40; i++)
            {
                mergeValue1IndexStatus[i] = "";
            }


            int[] detectLostDataCnt = new int[3];
            int[] detectLostDataCnt2 = new int[3];

            string[] boolDetectLostData = new string[3];

            for (int i = 0; i < 3; i++)//inital 0
            {
                detectLostDataCnt[i] = 0;
                detectLostDataCnt2[i] = 0;

                boolDetectLostData[i] = "begin";
            }


            // 使用 foreach 處理已讀取的資料
            foreach (var col_t2 in excelData)
            {
                //string cellText = col_t2[0]; // 相當於 A 列
                string cellText = col_t2.Length > 0 ? col_t2[0] : ""; // 相當於 A 列

                // 檢查字串是否包含 "Summary: "
                if (!string.IsNullOrEmpty(cellText) && cellText.Contains("Summary: "))
                {
                    // cntExcelDetect = 0;
                    //   SetMsg("[debug](7.1)檢查字串是否包含 \"Summary: ", UDFs.UDF.COLOR.WORK);

                }
                else
                {
                    // 如果這不是我們要找的 "Summary: " 行，則可以跳過
                    continue;
                }

                //2024/09/10
                //detectRawDataPhaseFrequencyRange
                //A行偵測

                if (!string.IsNullOrEmpty(cellText) &&
                    (cellText.Contains("6mic Phase -> Smooth") || cellText.Contains("6mic THD Ratio") || cellText.Contains("Relative Level (1.00000 kHz)"))
                    )
                {
                    // detectRawDataPhaseFrequencyRange(@"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\", "AV1-17IBOHVK-00005_A1-MIC_20240718_171107_pass");

                    var worksheet_p = workbook2.Sheets["6mic Phase -> Smooth"];

                    if (cellText.Contains("6mic Phase -> Smooth"))
                    {
                        worksheet_p = workbook2.Sheets["6mic Phase -> Smooth"];
                    }
                    else if (cellText.Contains("6mic THD Ratio"))
                    {
                        worksheet_p = workbook2.Sheets["6mic THD Ratio"];
                    }
                    else if (cellText.Contains("Relative Level (1.00000 kHz)"))
                    {
                        worksheet_p = workbook2.Sheets["Relative Level (1.00000 kHz)"];
                    }


                    // System.Threading.Thread.Sleep(500);
                    // 儲存偵測到的 Hz 欄位位置
                    List<int> hzColumns = new List<int>();

                    // 確保 worksheet_p 不是空
                    if (worksheet_p == null || worksheet_p.UsedRange == null)
                    {
                        errotStatus = "[LostData](6)Worksheet is null or has no used range.";
                        return false;
                    }
                    // 檢查 UsedRange 的行和列是否有值
                    if (worksheet_p.UsedRange.Columns.Count == 0 || worksheet_p.UsedRange.Rows.Count == 0)
                    {
                        errotStatus = "[LostData](7)Worksheet has no data in used range.";
                        return false;
                    }

                    // 偵測 Hz 欄位所在的列（假設在第 1 到第 5 行有 Hz 標題）
                    for (int col0 = 1; col0 <= worksheet_p.usedRange.Columns.Count; col0++)
                    {
                        //bool foundHz = false;  // 用於記錄是否找到 "Hz"

                        for (int row0 = 1; row0 <= 5; row0++) // 前幾行搜尋 "Hz" 字
                        {
                            // 防呆: 確認 Cells[row0, col0] 存在且不是 null
                            var cell = worksheet_p.Cells[row0, col0];
                            if (cell == null)
                            {
                                continue; // 若 cell 為 null，跳過本次迴圈
                            }
                            string cellValue = worksheet_p.Cells[row0, col0].Text;
                            if (cellValue == "Hz")
                            {
                                hzColumns.Add(col0);
                                // foundHz = true;
                                // Console.WriteLine($"偵測到 Hz 欄位在第 {col} 列");
                                break; // 偵測到欄位後跳出內層迴圈，避免重複偵測
                            }
                        }
                        // 防呆: 如果已經找到 "Hz"，不用繼續搜尋其他列
                        // if (foundHz)
                        // {
                        //continue; // 跳過剩下的行繼續檢查其他列
                        //  }
                    }

                    // 檢查是否偵測到任何 Hz 欄位
                    if (hzColumns.Count == 0)
                    {
                        // Console.WriteLine("未偵測到任何 Hz 欄位");
                        errotStatus = "[LostData](8)No any raw data";
                        return false;
                    }

                    // 從第 5 行開始讀取數據，因為數據從第 5 行開始
                    int startRow = 5;

                    int rowCount = worksheet_p.UsedRange.Rows.Count;

                    // 創建一個足夠大的陣列來存儲所有的 Hz 值
                    string[] hzValues = new string[rowCount + 1];

                    // System.Threading.Thread.Sleep(500);
                    // 批量讀取所有需要的 Hz 列的值
                    foreach (int col0 in hzColumns)
                    {
                        // 批量讀取當前列的範圍
                        Excel.Range range = worksheet_p.Range[worksheet_p.Cells[startRow, col0], worksheet_p.Cells[rowCount, col0]];
                        object[,] values = range.Value2 as object[,];

                        // System.Threading.Thread.Sleep(500);
                        // 將讀取到的值存入陣
                        for (int row0 = 1; row0 <= values.GetLength(0); row0++)
                        {
                            if (values[row0, 1] != null)
                            {
                                hzValues[row0 + startRow - 1] = values[row0, 1].ToString();

                                //============================
                                // System.Threading.Thread.Sleep(500);
                                // 將讀取的值轉換為 float
                                if (float.TryParse(values[row0, 1].ToString(), out float hzValue))
                                {

                                    if (hzValue / 100 >= 1)
                                    {

                                        if (cellText.Contains("6mic Phase -> Smooth") && (boolDetectLostData[0].Contains("begin") || boolDetectLostData[0].Contains("1st time")))
                                        {
                                            detectLostDataCnt[0]++;


                                            boolDetectLostData[0] = "1st time";

                                            if (boolDetectLostData[1].Contains("1st time"))
                                            {
                                                boolDetectLostData[1] = "end";
                                            }
                                            if (boolDetectLostData[2].Contains("1st time"))
                                            {
                                                boolDetectLostData[2] = "end";
                                            }

                                        }
                                        else if (cellText.Contains("6mic THD Ratio") && (boolDetectLostData[1].Contains("begin") || boolDetectLostData[1].Contains("1st time")))
                                        {
                                            detectLostDataCnt[1]++;


                                            boolDetectLostData[1] = "1st time";

                                            if (boolDetectLostData[0].Contains("1st time"))
                                            {
                                                boolDetectLostData[0] = "end";
                                            }
                                            if (boolDetectLostData[2].Contains("1st time"))
                                            {
                                                boolDetectLostData[2] = "end";
                                            }
                                        }
                                        else if (cellText.Contains("Relative Level (1.00000 kHz)") && (boolDetectLostData[2].Contains("begin") || boolDetectLostData[2].Contains("1st time")))
                                        {
                                            detectLostDataCnt[2]++;


                                            boolDetectLostData[2] = "1st time";

                                            if (boolDetectLostData[0].Contains("1st time"))
                                            {
                                                boolDetectLostData[0] = "end";
                                            }
                                            if (boolDetectLostData[1].Contains("1st time"))
                                            {
                                                boolDetectLostData[1] = "end";
                                            }
                                        }
                                    }
                                    /*
                                    if (hzValue / 1000 >= 1)
                                    {
                                        detectLostDataCnt2++;
                                    }*/
                                }
                                else
                                {
                                    // Console.WriteLine($"Row {row0}: Unable to convert value '{values[row0, 1]}' to float.");
                                }
                                //============================
                            }
                        }


                    }

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet_p);
                }
                //=====================
            }
            // 停止計時
            stopwatch.Stop();


            workbook2.Close(false);
            excelApp.Quit();

            System.Runtime.InteropServices.Marshal.ReleaseComObject(summarySheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook2);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);


            // 強制垃圾回收
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();



            if (detectLostDataCnt[0] < 550)//560
            {
                errotStatus = "[LostData](9)6mic Phase -> Smooth raw data lost data";
                return false;
            }
            else if (detectLostDataCnt[1] < 550)
            {
                errotStatus = "[LostData](9)6mic THD Ratio raw data lost data";
                return false;
            }
            else if (detectLostDataCnt[2] < (550))
            {
                errotStatus = "[LostData](9)Relative Level (1.00000 kHz) raw data lost data";
                return false;
            }


            return true;

        }

        bool detectLostDataFrequencySoundcheck(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");

            string str = string.Empty;
            var excelApp = new Excel.Application();
            //路徑需要確認
            string ExcelOutputPathSn = @"D:\Dixie_AV_Bar_AP_Data\";
            // string ExcelOutputPathSn = @"C:\Dixie_A1_optput\tmp result\";
            //C:\Dixie_A1_optput\tmp result
            //[DEBUG]
            //string ExcelOutputPathSn = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            //sn = "AV1XBXHVKX_XH-0003_01";
            //======

            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時


            excelApp.Visible = false;//true 是顯示  false 是不顯示


            var workbook2 = excelApp.Workbooks.Open(ExcelOutputPathSn + sn + ".xlsx");
            //var worksheet2 = workbook2.Sheets["Summary"];


            sn = SDriverX.g_modelInfo.sSn;


            //SetMsg("[debug](3)偵測excel資料", UDFs.UDF.COLOR.WORK);
            List<string[]> excelData = new List<string[]>();

            // 確保 workbook2 和表格 "Summary" 存在
            if (workbook2 == null)
            {
                errotStatus = "[LostData](1)Workbook is null.";
                return false;
            }
            Excel.Worksheet summarySheet = null;
            try
            {
                summarySheet = workbook2.Sheets["8mic Phase"];
            }
            catch
            {
                errotStatus = "[LostData](2)Worksheet '8mic Phase' not found.";
                return false;
            }

            // 預讀取整個表格的所有資料至本地變數
            Excel.Range usedRange = workbook2.Sheets["8mic Phase"].UsedRange;

            // 檢查表格的 UsedRange 是否有效
            if (usedRange == null || usedRange.Rows.Count == 0 || usedRange.Columns.Count == 0)
            {
                errotStatus = "[LostData](3)Used range is empty or invalid.";
                return false;
            }
            int totalRows = usedRange.Rows.Count;
            int totalColumns = usedRange.Columns.Count;

            // 使用批量讀取方法將資料一次性讀取進陣列
            object[,] allData = usedRange.Value2; // 使用 Value2 來獲取原始值，速度會快很多

            if (allData == null)
            {
                errotStatus = "[LostData](4)Failed to read data from the worksheet.";
                return false;
            }
            // 將資料讀入內存
            for (int i = 1; i <= totalRows; i++)
            {
                string[] rowData = new string[totalColumns];
                for (int j = 1; j <= totalColumns; j++)
                {
                    // 防止 allData 中的資料為 null，並將 object 轉換為 string
                    object cellValue = allData[i, j];
                    rowData[j - 1] = cellValue?.ToString() ?? string.Empty; // 若值為 null，則存入空字符串
                }
                excelData.Add(rowData);
            }
            // 確保 excelData 有效
            if (excelData.Count == 0)
            {
                errotStatus = "[LostData](5)No data was added to excelData.";
                return false;
            }


            string[] mergeValue1IndexStatus = new string[40];//32
            for (int i = 0; i < 40; i++)
            {
                mergeValue1IndexStatus[i] = "";
            }


            int[] detectLostDataCnt = new int[3];
            int[] detectLostDataCnt2 = new int[3];

            string[] boolDetectLostData = new string[3];

            for (int i = 0; i < 3; i++)//inital 0
            {
                detectLostDataCnt[i] = 0;
                detectLostDataCnt2[i] = 0;

                boolDetectLostData[i] = "begin";
            }


            // 使用 foreach 處理已讀取的資料
            foreach (var col_t2 in excelData)
            {
                //@@@@@
                //string cellText = col_t2[0]; // 相當於 A 列
                string cellText = col_t2.Length > 0 ? col_t2[0] : ""; // 相當於 A 列

                /*
                // 檢查字串是否包含 "Summary: "
                if (!string.IsNullOrEmpty(cellText) && cellText.Contains("Summary: "))
                {
                    // cntExcelDetect = 0;
                    //   SetMsg("[debug](7.1)檢查字串是否包含 \"Summary: ", UDFs.UDF.COLOR.WORK);

                }
                else
                {
                    // 如果這不是我們要找的 "Summary: " 行，則可以跳過
                    continue;
                }*/

                //2024/09/10
                //detectRawDataPhaseFrequencyRange
                //A行偵測

                if (!string.IsNullOrEmpty(cellText) &&
                    (cellText.Contains("8mic Phase"))
                    )
                {
                    // detectRawDataPhaseFrequencyRange(@"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\", "AV1-17IBOHVK-00005_A1-MIC_20240718_171107_pass");

                    var worksheet_p = workbook2.Sheets["8mic Phase"];
                    /*
                    if (cellText.Contains("6mic Phase -> Smooth"))
                    {
                        worksheet_p = workbook2.Sheets["6mic Phase -> Smooth"];
                    }
                    else if (cellText.Contains("6mic THD Ratio"))
                    {
                        worksheet_p = workbook2.Sheets["6mic THD Ratio"];
                    }
                    else if (cellText.Contains("Relative Level (1.00000 kHz)"))
                    {
                        worksheet_p = workbook2.Sheets["Relative Level (1.00000 kHz)"];
                    }
                    */

                    // System.Threading.Thread.Sleep(500);
                    // 儲存偵測到的 Hz 欄位位置
                    List<int> hzColumns = new List<int>();

                    // 確保 worksheet_p 不是空
                    if (worksheet_p == null || worksheet_p.UsedRange == null)
                    {
                        errotStatus = "[LostData](6)Worksheet is null or has no used range.";
                        return false;
                    }
                    // 檢查 UsedRange 的行和列是否有值
                    if (worksheet_p.UsedRange.Columns.Count == 0 || worksheet_p.UsedRange.Rows.Count == 0)
                    {
                        errotStatus = "[LostData](7)Worksheet has no data in used range.";
                        return false;
                    }

                    // 偵測 Hz 欄位所在的列（假設在第 1 到第 5 行有 Hz 標題）
                    for (int col0 = 1; col0 <= worksheet_p.usedRange.Columns.Count; col0++)
                    {
                        //bool foundHz = false;  // 用於記錄是否找到 "Hz"

                        for (int row0 = 1; row0 <= 5; row0++) // 前幾行搜尋 "Hz" 字
                        {
                            // 防呆: 確認 Cells[row0, col0] 存在且不是 null
                            var cell = worksheet_p.Cells[row0, col0];
                            if (cell == null)
                            {
                                continue; // 若 cell 為 null，跳過本次迴圈
                            }
                            string cellValue = worksheet_p.Cells[row0, col0].Text;
                            if (cellValue == "Hz")
                            {
                                hzColumns.Add(col0);
                                // foundHz = true;
                                // Console.WriteLine($"偵測到 Hz 欄位在第 {col} 列");
                                break; // 偵測到欄位後跳出內層迴圈，避免重複偵測
                            }
                        }
                        // 防呆: 如果已經找到 "Hz"，不用繼續搜尋其他列
                        // if (foundHz)
                        // {
                        //continue; // 跳過剩下的行繼續檢查其他列
                        //  }
                    }

                    // 檢查是否偵測到任何 Hz 欄位
                    if (hzColumns.Count == 0)
                    {
                        // Console.WriteLine("未偵測到任何 Hz 欄位");
                        errotStatus = "[LostData](8)No any raw data";
                        return false;
                    }

                    // 從第 5 行開始讀取數據，因為數據從第 5 行開始
                    int startRow = 5;

                    int rowCount = worksheet_p.UsedRange.Rows.Count;

                    // 創建一個足夠大的陣列來存儲所有的 Hz 值
                    string[] hzValues = new string[rowCount + 1];

                    // System.Threading.Thread.Sleep(500);
                    // 批量讀取所有需要的 Hz 列的值
                    foreach (int col0 in hzColumns)
                    {
                        // 批量讀取當前列的範圍
                        Excel.Range range = worksheet_p.Range[worksheet_p.Cells[startRow, col0], worksheet_p.Cells[rowCount, col0]];
                        object[,] values = range.Value2 as object[,];

                        // System.Threading.Thread.Sleep(500);
                        // 將讀取到的值存入陣
                        for (int row0 = 1; row0 <= values.GetLength(0); row0++)
                        {
                            if (values[row0, 1] != null)
                            {
                                hzValues[row0 + startRow - 1] = values[row0, 1].ToString();

                                //============================
                                // System.Threading.Thread.Sleep(500);
                                // 將讀取的值轉換為 float
                                if (float.TryParse(values[row0, 1].ToString(), out float hzValue))
                                {

                                    if (hzValue / 100 >= 1)
                                    {

                                        if (cellText.Contains("8mic Phase") && (boolDetectLostData[0].Contains("begin") || boolDetectLostData[0].Contains("1st time")))
                                        {
                                            detectLostDataCnt[0]++;


                                            boolDetectLostData[0] = "1st time";

                                            if (boolDetectLostData[1].Contains("1st time"))
                                            {
                                                boolDetectLostData[1] = "end";
                                            }
                                            if (boolDetectLostData[2].Contains("1st time"))
                                            {
                                                boolDetectLostData[2] = "end";
                                            }

                                        }
                                        /*
                                        else if (cellText.Contains("6mic THD Ratio") && (boolDetectLostData[1].Contains("begin") || boolDetectLostData[1].Contains("1st time")))
                                        {
                                            detectLostDataCnt[1]++;


                                            boolDetectLostData[1] = "1st time";

                                            if (boolDetectLostData[0].Contains("1st time"))
                                            {
                                                boolDetectLostData[0] = "end";
                                            }
                                            if (boolDetectLostData[2].Contains("1st time"))
                                            {
                                                boolDetectLostData[2] = "end";
                                            }
                                        }
                                        else if (cellText.Contains("Relative Level (1.00000 kHz)") && (boolDetectLostData[2].Contains("begin") || boolDetectLostData[2].Contains("1st time")))
                                        {
                                            detectLostDataCnt[2]++;


                                            boolDetectLostData[2] = "1st time";

                                            if (boolDetectLostData[0].Contains("1st time"))
                                            {
                                                boolDetectLostData[0] = "end";
                                            }
                                            if (boolDetectLostData[1].Contains("1st time"))
                                            {
                                                boolDetectLostData[1] = "end";
                                            }
                                        }
                                        */
                                    }
                                    /*
                                    if (hzValue / 1000 >= 1)
                                    {
                                        detectLostDataCnt2++;
                                    }*/
                                }
                                else
                                {
                                    // Console.WriteLine($"Row {row0}: Unable to convert value '{values[row0, 1]}' to float.");
                                }
                                //============================
                            }
                        }


                    }

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet_p);
                }
                //=====================
            }
            // 停止計時
            stopwatch.Stop();


            workbook2.Close(false);
            excelApp.Quit();

            System.Runtime.InteropServices.Marshal.ReleaseComObject(summarySheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook2);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);


            // 強制垃圾回收
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();



            if (detectLostDataCnt[0] < 550)//560
            {
                errotStatus = "[LostData](9)8mic Phase raw data lost data";
                return false;
            }
            else
            {
                Console.WriteLine("good");
            }
            /*
            else if (detectLostDataCnt[1] < 550)
            {
                errotStatus = "[LostData](9)6mic THD Ratio raw data lost data";
                return false;
            }
            else if (detectLostDataCnt[2] < (550))
            {
                errotStatus = "[LostData](9)Relative Level (1.00000 kHz) raw data lost data";
                return false;
            }*/


            return true;

        }
        bool scOutputDataFormatKeyWordExcel()
        {
            // 假設 ExcelOutputPath 是路徑的變數，並且你要載入包含 "8L_Data" 關鍵字的 Excel 檔案
            string ExcelOutputPath = @"D:\Dixie_8L\8L_test_result\";
            // string sn = "8L_Data";  // 關鍵字部分
            string[] files = Directory.GetFiles(ExcelOutputPath, "*8L_Result*.xlsx");

            // 檢查是否有符合的檔案
            if (files.Length > 0)
            {
                // 初始化 Excel 應用程式
                var excelApp3 = new Excel.Application();


                //======================

                // 用於存儲最新的檔案資訊
                string latestFile = null;

                //DateTime.MinValue     0001 - 01 - 01 00:00:00
                DateTime latestCreationTime = DateTime.MinValue; // 設為最小值以便開始比對

                // 迴圈處理所有找到的檔案
                foreach (string fileToOpen in files)
                {
                    // 建立 FileInfo 物件
                    FileInfo fileInfo = new FileInfo(fileToOpen);
                    // 獲取文件的最新Write時間
                    DateTime creationTime = fileInfo.LastWriteTime;

                    // 比較創建時間，保留最新的檔案
                    if (creationTime > latestCreationTime)
                    {
                        latestCreationTime = creationTime;
                        latestFile = fileToOpen;
                    }
                }

                // 如果找到創建時間最晚的檔案，打開並處理
                if (latestFile != null)
                {
                    var workbook3 = excelApp3.Workbooks.Open(latestFile);
                    insert_sc_excel_result(workbook3);
                }


                //=======================


                // 完成所有檔案處理後，關閉 Excel 應用程式
                excelApp3.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp3);

                // 強制垃圾回收
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            else
            {
                //  Console.WriteLine("找不到包含關鍵字 '" + sn + "' 的 Excel 檔案。");
            }
            //=====
            return true;
        }
        bool APscOutputDataFormatKeyWordExcel()
        {
            //@@@@@
            // 假設 ExcelOutputPath 是路徑的變數，並且你要載入包含 "8L_Data" 關鍵字的 Excel 檔案
            //string ExcelOutputPath = @"D:\Dixie_8L\8L_test_result\";@@@
            string ExcelOutputPath = @"D:\Dixie_8L\8Mic_phase\8mic_phase_test_raw\";

            // string sn = "8L_Data";  // 關鍵字部分
            string[] files = Directory.GetFiles(ExcelOutputPath, "*.xlsx");

            // 檢查是否有符合的檔案
            if (files.Length > 0)
            {
                // 初始化 Excel 應用程式
                var excelApp3 = new Excel.Application();


                //======================

                // 用於存儲最新的檔案資訊
                string latestFile = null;

                //DateTime.MinValue     0001 - 01 - 01 00:00:00
                DateTime latestCreationTime = DateTime.MinValue; // 設為最小值以便開始比對

                // 迴圈處理所有找到的檔案
                foreach (string fileToOpen in files)
                {
                    // 建立 FileInfo 物件
                    FileInfo fileInfo = new FileInfo(fileToOpen);
                    // 獲取文件的最新Write時間
                    DateTime creationTime = fileInfo.LastWriteTime;

                    // 比較創建時間，保留最新的檔案
                    if (creationTime > latestCreationTime)
                    {
                        latestCreationTime = creationTime;
                        latestFile = fileToOpen;
                    }
                }

                // 如果找到創建時間最晚的檔案，打開並處理
                if (latestFile != null)
                {
                    var workbook3 = excelApp3.Workbooks.Open(latestFile);
                    // insert_sc_excel_result(workbook3);
                    T5_insert_ap_excel_data_result_debug(workbook3);
                }


                //=======================


                // 完成所有檔案處理後，關閉 Excel 應用程式
                excelApp3.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp3);

                // 強制垃圾回收
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            else
            {
                //  Console.WriteLine("找不到包含關鍵字 '" + sn + "' 的 Excel 檔案。");
            }
            //=====
            return true;
        }
        bool insert_sc_excel_result(Excel.Workbook workbook2)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            int row = 10;
            int col = 11;
            string str = string.Empty;
            var excelApp = new Excel.Application();

            //string ExcelOutputPath = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            string ExcelOutputPath = @"D:\Dixie_8L\8L_test_result\";
            string ResultFile = ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv";
            // SetMsg("[debug](1)start", UDFs.UDF.COLOR.WORK);
            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時

            if (System.IO.File.Exists(ResultFile) == false)//查看文件是否存在
            {

                System.IO.File.Copy(@"D:\Dixie_8L\8L_test_result\DIXIE_T5_SAMPLE.csv", ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv", true);
                // 創建檔案並立即釋放
                /*
                using (var fs = File.Create(ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv"))
                {
                    // 可在此添加內容到文件，若不需要可以留空
                }*/
                // //[loop test]
                //File.Copy(ExcelOutputPath + "DIXIE_T5_SAMPLE_loppTest_20240915.csv", ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv", true);

            }
            excelApp.Visible = false;//true 是顯示  false 是不顯示


            var workbook = excelApp.Workbooks.Open(ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv");
            var worksheet = workbook.Worksheets[1];

            //================
            //var workbook2 = excelApp.Workbooks.Open(ExcelOutputPath + sn + ".xlsx");
            //[loop test]
            //var workbook2 = excelApp.Workbooks.Open(@"C:\Users\cry30\Desktop\Dixie\Sandra\T5-data\T5_20240915\pool\" + sn + ".xlsx");

            var worksheet2 = workbook2.Worksheets[1];//"8L_Data"
            //====================
            //------------------     
            //紀錄INDEX STATUS的指針
            for (int i = 10; worksheet.Cells[i, 10].text != ""; i++)
            {
                row++;
            }//row = 11



            //====(load info)=========
            //col row
            worksheet.Cells[1][1] = "SeqNum";
            worksheet.Cells[2][1] = "Status";
            worksheet.Cells[3][1] = "Comment";
            worksheet.Cells[4][1] = "ErrorLine";
            worksheet.Cells[5][1] = "ErrorCode";
            worksheet.Cells[6][1] = "FailValue";
            worksheet.Cells[7][1] = "Test_Start_Time";
            worksheet.Cells[8][1] = "UnixTime";
            worksheet.Cells[9][1] = "DurationTime";
            worksheet.Cells[10][1] = "8L_SN";
            worksheet.Cells[11][1] = "8L_sn_lv";
            worksheet.Cells[12][1] = "fw_ver";
            //----
            //col row

            worksheet.Cells[2][2] = "T";
            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            //----
            worksheet.Cells[2][3] = "U";
            worksheet.Cells[2][4] = "L";
            worksheet.Cells[2][5] = "E";

            //----
            //col row
            worksheet.Cells[2][6] = "#S";
            worksheet.Cells[4][6] = "10.2.100.73";
            worksheet.Cells[6][6] = "SCRIPT_VER:V1.1.0";
            //----
            //col row
            worksheet.Cells[2][7] = "#P";
            worksheet.Cells[3][7] = "D:\\Dixie_8L\\AUT\\Dixie_8L_DVT1_20240829.sqc";
            //----
            //col row
            worksheet.Cells[2][8] = "#B";
            worksheet.Cells[3][8] = "VC";
            worksheet.Cells[4][8] = "DIXIE";
            worksheet.Cells[5][8] = "T5";
            //STEP(PB2)
            worksheet.Cells[6][8] = "MP";
            worksheet.Cells[7][8] = "AMTRAN_VN";
            //-------

            //col row
            worksheet.Cells[2][9] = "#D";
            worksheet.Cells[3][9] = "Edmond Lai";//"default owner";
            worksheet.Cells[4][9] = "21/01/2025 14:13";
            worksheet.Cells[5][9] = "Released";
            worksheet.Cells[6][9] = "10";
            //-------

            // worksheet.Cells[4][2] = "MAC add: XXXX";
            //Test_Start_Time	UnixTime	DurationTime	8L_SN  fw_ver
            // worksheet.Cells[7][4] = DateTime.Now.ToString();
            // worksheet.Cells[8][4] = DateTimeOffset.Now.ToString();
            //DateTimeOffset.UtcNow
            //2024/8/27 18:20:15 +08:00   
            // worksheet.Cells[8][4] = DateTimeOffset.Now.Second.ToString();
            // worksheet.Cells[9][4] = "DurationTime";
            //   sn = textBoxSn.Text;
            //sn = "94N2144730086X1";
            // worksheet.Cells[10][4] = sn;

            // worksheet.Cells[12][4] = "001_20240823_122905";
            //111.11.11.111	ff80::5e7:82fe:bc1:6f50%11	SCRIPT_VER:20220523
            // worksheet.Cells[4][6] = "111.11.11.111";
            // worksheet.Cells[5][6] = "ff80::5e7:82fe:bc1:6f50%11";

            //Test script filename (D:\st_8l_iq\IQ_v5_st.tps)
            //worksheet.Cells[3][7] = "D:\\st_8l_iq\\IQ_v5_st.tp";

            //default owner	date Default Version
            //Chloe Liao	1/3/2023 09:27  4th



            //no.
            worksheet.Cells[1][row] = (row - 9).ToString();
            // Pass/Fail
            worksheet.Cells[2][row] = "P";
            strScPassFail = "P";
            //Test_Start_Time
            worksheet.Cells[7][row] = DateTime.Now.ToString("HH:mm:ss");// ("yyyy/MM/dd HH:mm:ss");
            //UnixTime
            worksheet.Cells[8][row] = DateTimeOffset.Now.ToString();
            //	DurationTime
            worksheet.Cells[9][row] = "DurationTime";
            //	8L_SN	
            //worksheet.Cells[10][row] = sn;
            worksheet.Cells[10][row] = worksheet2.Cells[1][1];
            //	8L_sn_lv	
            worksheet.Cells[11][row] = "AV";
            //fw_ver
            // worksheet.Cells[12][row] = "005_20241031_121314";
            worksheet.Cells[12][row] = dixieFwVer;
            //E10 error code
            //C10 comment

            //---------------------------------
            int col2 = 1;//列
            col = 13;//列
            int row2 = 1;
            //row = 11;//行


            // 打開 Excel 檔案
            // Excel.Application excelApp = new Excel.Application();
            //  Excel.Workbook workbook2 = excelApp.Workbooks.Open("YourFilePath.xlsx");

            //var workbook2 = excelApp.Workbooks.Open(ExcelOutputPath + sn + ".xlsx");
            //var worksheet2 = workbook2.Worksheets[1];

#if true  //2024/10/01
            // 搜尋名稱為 "text" 的工作表
            // string searchSheetName = "";
            int cnt0 = 1;
            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {

                if (sheet.Name != "")
                {
                    //--Recod INDEX STATUS)--
                    worksheet.Cells[col][1] = sheet.Name;// 找到後存檔
                    worksheet.Cells[col][3] = "TRUE";
                    worksheet.Cells[col][4] = "TRUE";
                    worksheet.Cells[col][5] = "T0" + cnt0.ToString();

                    cnt0++;
                    //--------
                    col++;



                }
                else
                {
                    break; // 搜尋完畢退出
                }
            }
#endif
            // 假設你知道工作表的數量
            // Excel.Worksheet[] worksheets2 = new Excel.Worksheet[col-13+1]; // 這裡假設有(col-13+1)個工作表

            col = 13;//重置起始位置

            /*
            if (worksheet2 != null)
            {
                Console.WriteLine("找到工作表: " + worksheet2.Name);
            }
            else
            {
                Console.WriteLine("未找到名稱為 'text' 的工作表");
            }
            */

            //-------------------------------

            //抓worksheet("8L_Result")的 result  row:6 col:2



            //  for (row2 = 1; row2 <= worksheet2.UsedRange.Rows.Count; row2++)

            /*[INDEX STATUS]*/

            //Excel.Worksheet[] worksheet2 = new workbook2.Worksheet[col-13+1];


            // 將每個工作表添加到陣列中
            // worksheets2[0] = workbook2.Worksheets[1]; // 第一個工作表
            //  worksheets2[1] = workbook2.Worksheets[2]; // 第二個工作表
            // worksheets2[2] = workbook2.Worksheets[3]; // 第三個工作表
            //--------------------------
            //測試
            // 獲取名為 "text" 的工作表
            //Excel.Worksheet[] worksheet_tmp = null; ;

            //var worksheet2 = workbook2.Worksheets[1];

            string mergeValue1IndexStatus = "";

            // 獲取名為 "text" 的工作表
            // Excel.Worksheet worksheet_t = null;
            bool ErrorCodefalg = true;


            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {
                //if (sheet.Name != "" && sheet.Name != "Sheet34")
                if (sheet.Name != "" && !sheet.Name.Contains("Sheet"))
                {
                    //worksheet_t = sheet;
                    //break; // 找到後退出迴圈

                    // 確認工作表存在
                    //row,col
                    //string cellText = worksheet_t.Cells[2, 6].Text;
                    for (int col_tmp = 1; col_tmp <= 6; col_tmp++)
                    {
                        // int col_tmp = 6;
                        string cellText = sheet.Cells[6, col_tmp].Text;

                        //=======[INDEX STATUS]==============
                        // 判斷單元格內容並給 `mergeValue1IndexStatus` 賦值

                        if (cellText.Contains("N/A"))
                        {
                            mergeValue1IndexStatus = "N/A";

                            // strScPassFail = "T";
                            break;
                        }
                        else if (cellText.Contains("PASS"))
                        {
                            mergeValue1IndexStatus = "TRUE";
                            //strScPassFail = "T";
                            break;
                        }
                        else if (cellText.Contains("FAIL"))
                        {
                            mergeValue1IndexStatus = "FALSE";
                            // Pass/Fail
                            worksheet.Cells[2][row] = "F";
                            strScPassFail = "F";

                            if (ErrorCodefalg == true)
                            {
                                ErrorCodefalg = false;
                                //E10 error code
                                // worksheet.Cells[5][row] = "A22";
                                worksheet.Cells[5][row] = worksheet.Cells[col][5];
                                //C10 comment
                                // worksheet.Cells[3][row] = "AUDIO soundcheck raw data test fail";
                                worksheet.Cells[3][row] = worksheet.Cells[col][1];
                            }
                            break;
                        }
                    }
                    //=======[INDEX STATUS]==============
                    // 設置結果到目標工作表的單元格中 (假設 `worksheet` 已經被初始化)
                    //worksheet.Cells[col][ 4].Value = mergeValue1IndexStatus;
                    //worksheet.Cells[col + 1][ 4].Value = mergeValue1IndexStatus;

                    //--記錄 INDEX STATUS--
                    worksheet.Cells[col][row].Value = mergeValue1IndexStatus;
                    if (col % 2 == 0)
                    {
                        worksheet.Cells[col + 1][row].Value = mergeValue1IndexStatus;
                    }

                    // 更新列索引
                    col++;

                }
                else
                {
                    break;
                }



            }

            //======================
            // 清除第 80 欄的所有資料
            /*
            int lastRow45 = worksheet.Cells[worksheet.Rows.Count, 80].End(Excel.XlDirection.xlUp).Row;
            for (int row45 = 1; row45 <= lastRow45; row45++)
            {
                worksheet.Cells[row45, 80].ClearContents();
            }
            */
            //TODO  @@@@@
            //col row
            worksheet.Cells[72][1] = "Tonal Noise";
            worksheet.Cells[72][3] = "TRUE";
            worksheet.Cells[72][4] = "TRUE";
            worksheet.Cells[72][5] = "T060";
            if (boolTonalNoiseT5 == false)
            {
                worksheet.Cells[72][row] = "FALSE";

                //=============
                // worksheet.Cells[5][row] = "A22";
                worksheet.Cells[5][row] = "T060";
                //C10 comment
                // worksheet.Cells[3][row] = "AUDIO soundcheck raw data test fail";
                worksheet.Cells[3][row] = "Tonal Noise";

                worksheet.Cells[2][row] = "F";

                strScPassFail = "F";
                //=============
            }
            else
            {
                worksheet.Cells[72][row] = "TRUE";
            }

            //======================


            //--------------------------
#if false
            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {
                string mergeValue1IndexStatus = "";

                // 確保工作表名稱不為空
                if (!string.IsNullOrEmpty(sheet.Name))
                {

                    //=======[INDEX STATUS]==============
                    // 判斷單元格內容並給 `mergeValue1IndexStatus` 賦值
                    string cellText = sheet.Cells[2, 6].Text;
                    if (cellText.Contains("N/A"))
                    {
                        mergeValue1IndexStatus = "N/A";
                    }
                    else if (cellText.Contains("PASS"))
                    {
                        mergeValue1IndexStatus = "TRUE";
                    }
                    else if (cellText.Contains("FAIL"))
                    {
                        mergeValue1IndexStatus = "FALSE";
                    }

                    //=======[INDEX STATUS]==============
                    // 設置結果到目標工作表的單元格中 (假設 `worksheet` 已經被初始化)
                    worksheet.Cells[col, 4].Value = mergeValue1IndexStatus;
                    worksheet.Cells[col + 1, 4].Value = mergeValue1IndexStatus;

                    //--記錄 INDEX STATUS--
                    worksheet.Cells[col, row].Value = mergeValue1IndexStatus;
                    worksheet.Cells[col + 1, row].Value = mergeValue1IndexStatus;

                    // 更新列索引
                    col++;
                }
                else
                {
                    break; // 搜尋完畢退出
                }
            }
#endif
            //---------------------------------
            // 停止計時
            stopwatch.Stop();
            //duration : 程式的執行時間 
            //I10 I11 I12 ....
            worksheet.Cells[9][row] = stopwatch.ElapsedMilliseconds.ToString();

            workbook.Save();

            workbook.Close(true);
            workbook2.Close(false);  // false 表示不儲存變更
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook2);

            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet2);
            excelApp.Quit();
            System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

            // 強制垃圾回收
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();

            return true;
        }
        bool insert_sc_excel_result_original(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            int row = 10;
            int col = 11;
            string str = string.Empty;
            var excelApp = new Excel.Application();


            string ExcelOutputPath = @"D:\Dixie_8L\8L_test_result\";
            string ResultFile = ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv";

            Stopwatch stopwatch = new Stopwatch();//計時器
            stopwatch.Start(); // 開始計時

            if (System.IO.File.Exists(ResultFile) == false)//查看文件是否存在
            {
                System.IO.File.Copy(ExcelOutputPath + "DIXIE_T5_SAMPLE.csv", ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv", true);
            }
            excelApp.Visible = false;//true 是顯示  false 是不顯示


            var workbook = excelApp.Workbooks.Open(ExcelOutputPath + "DIXIE_T5_" + sYMD + ".csv");
            var worksheet = workbook.Worksheets[1];

            var workbook2 = excelApp.Workbooks.Open(ExcelOutputPath + sn + ".xlsx");


            //------------------     
            //紀錄INDEX STATUS的指針
            for (int i = 10; worksheet.Cells[i, 10].text != ""; i++)
            {
                row++;
            }//row = 11



            //====(load info)=========


            //7 / 5 / 2024 09:39  MAC add:XXXC8C18B3D7
            worksheet.Cells[3][2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            // worksheet.Cells[4][2] = "MAC add: XXXX";
            //Test_Start_Time	UnixTime	DurationTime	8L_SN  fw_ver
            // worksheet.Cells[7][4] = DateTime.Now.ToString();
            // worksheet.Cells[8][4] = DateTimeOffset.Now.ToString();
            //DateTimeOffset.UtcNow
            //2024/8/27 18:20:15 +08:00   
            // worksheet.Cells[8][4] = DateTimeOffset.Now.Second.ToString();
            // worksheet.Cells[9][4] = "DurationTime";
            //   sn = textBoxSn.Text;
            //sn = "2429AP03A3F8";
            sn = SDriverX.g_modelInfo.sSn;
            // worksheet.Cells[10][4] = sn;

            // worksheet.Cells[12][4] = "001_20240823_122905";
            //111.11.11.111	ff80::5e7:82fe:bc1:6f50%11	SCRIPT_VER:20220523
            // worksheet.Cells[4][6] = "111.11.11.111";
            // worksheet.Cells[5][6] = "ff80::5e7:82fe:bc1:6f50%11";
            worksheet.Cells[6][6] = "SCRIPT_VER:Dixie_8L_DVT1_20240829";
            //Test script filename (D:\st_8l_iq\IQ_v5_st.tps)
            //worksheet.Cells[3][7] = "D:\\st_8l_iq\\IQ_v5_st.tp";
            //STEP(PB2)
            worksheet.Cells[6][8] = "PB2";
            //default owner	date Default Version
            //Chloe Liao	1/3/2023 09:27  4th
            worksheet.Cells[3][9] = "Edmond Lai";
            worksheet.Cells[4][9] = "22/8/2024 16:40";
            worksheet.Cells[6][9] = "1";

            //no.
            worksheet.Cells[1][row] = (row - 9).ToString();
            // Pass/Fail
            worksheet.Cells[2][row] = "P";
            //Test_Start_Time
            worksheet.Cells[7][row] = DateTime.Now.ToString("HH:mm:ss");// ("yyyy/MM/dd HH:mm:ss");
            //UnixTime
            worksheet.Cells[8][row] = DateTimeOffset.Now.ToString();
            //	DurationTime
            worksheet.Cells[9][row] = "DurationTime";
            //	8L_SN	
            worksheet.Cells[10][row] = sn;
            //	8L_sn_lv	
            worksheet.Cells[11][row] = "AV";
            //fw_ver
            worksheet.Cells[12][row] = "001_20240823_122905";

            //---------------------------------
            int col2 = 1;//列
            col = 13;//列
            int row2 = 1;
            //row = 11;//行


            // 打開 Excel 檔案
            // Excel.Application excelApp = new Excel.Application();
            //  Excel.Workbook workbook2 = excelApp.Workbooks.Open("YourFilePath.xlsx");

            //var workbook2 = excelApp.Workbooks.Open(ExcelOutputPath + sn + ".xlsx");
            //var worksheet2 = workbook2.Worksheets[1];

#if false
            // 搜尋名稱為 "text" 的工作表
            // string searchSheetName = "";

            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {
               
                if (sheet.Name != "")
                {
                    //--Recod INDEX STATUS)--
                    worksheet.Cells[col][1] = sheet.Name;// 找到後存檔
                    col++;



                }
                else
                {
                    break; // 搜尋完畢退出
                }
            }
#endif
            // 假設你知道工作表的數量
            // Excel.Worksheet[] worksheets2 = new Excel.Worksheet[col-13+1]; // 這裡假設有(col-13+1)個工作表

            col = 13;//重置起始位置

            /*
            if (worksheet2 != null)
            {
                Console.WriteLine("找到工作表: " + worksheet2.Name);
            }
            else
            {
                Console.WriteLine("未找到名稱為 'text' 的工作表");
            }
            */

            //-------------------------------

            //抓worksheet("8L_Result")的 result  row:6 col:2



            //  for (row2 = 1; row2 <= worksheet2.UsedRange.Rows.Count; row2++)

            /*[INDEX STATUS]*/

            //Excel.Worksheet[] worksheet2 = new workbook2.Worksheet[col-13+1];


            // 將每個工作表添加到陣列中
            // worksheets2[0] = workbook2.Worksheets[1]; // 第一個工作表
            //  worksheets2[1] = workbook2.Worksheets[2]; // 第二個工作表
            // worksheets2[2] = workbook2.Worksheets[3]; // 第三個工作表
            //--------------------------
            //測試
            // 獲取名為 "text" 的工作表
            //Excel.Worksheet[] worksheet_tmp = null; ;

            //var worksheet2 = workbook2.Worksheets[1];

            string mergeValue1IndexStatus = "";

            // 獲取名為 "text" 的工作表
            // Excel.Worksheet worksheet_t = null;
            bool ErrorCodefalg = true;
            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {
                if (sheet.Name != "" && sheet.Name != "Sheet34")
                {
                    //worksheet_t = sheet;
                    //break; // 找到後退出迴圈

                    // 確認工作表存在
                    //string cellText = worksheet_t.Cells[2, 6].Text;
                    string cellText = sheet.Cells[6, 2].Text;
                    //=======[INDEX STATUS]==============
                    // 判斷單元格內容並給 `mergeValue1IndexStatus` 賦值

                    if (cellText.Contains("N/A"))
                    {
                        mergeValue1IndexStatus = "N/A";
                    }
                    else if (cellText.Contains("PASS"))
                    {
                        mergeValue1IndexStatus = "TRUE";
                    }
                    else if (cellText.Contains("FAIL"))
                    {
                        mergeValue1IndexStatus = "FALSE";
                        // Pass/Fail
                        worksheet.Cells[2][row] = "F";

                        if (ErrorCodefalg == true)
                        {
                            ErrorCodefalg = false;
                            //E10 error code
                            //worksheet.Cells[5][row] = "A21";
                            //C10 comment
                            //worksheet.Cells[3][row] = "AUDIO AP raw data test fail";

                            //E10 error code
                            worksheet.Cells[5][row] = worksheet.Cells[col][5];
                            //C10 comment
                            worksheet.Cells[3][row] = worksheet.Cells[col][1];
                        }

                    }

                    //=======[INDEX STATUS]==============
                    // 設置結果到目標工作表的單元格中 (假設 `worksheet` 已經被初始化)
                    //worksheet.Cells[col][ 4].Value = mergeValue1IndexStatus;
                    //worksheet.Cells[col + 1][ 4].Value = mergeValue1IndexStatus;

                    //--記錄 INDEX STATUS--
                    worksheet.Cells[col][row].Value = mergeValue1IndexStatus;
                    if (col % 2 == 0)
                    {
                        worksheet.Cells[col + 1][row].Value = mergeValue1IndexStatus;
                    }

                    // 更新列索引
                    col++;

                }
                else
                {
                    break;
                }



            }







            //--------------------------
#if false
            foreach (Excel.Worksheet sheet in workbook2.Sheets)
            {
                string mergeValue1IndexStatus = "";

                // 確保工作表名稱不為空
                if (!string.IsNullOrEmpty(sheet.Name))
                {

                    //=======[INDEX STATUS]==============
                    // 判斷單元格內容並給 `mergeValue1IndexStatus` 賦值
                    string cellText = sheet.Cells[2, 6].Text;
                    if (cellText.Contains("N/A"))
                    {
                        mergeValue1IndexStatus = "N/A";
                    }
                    else if (cellText.Contains("PASS"))
                    {
                        mergeValue1IndexStatus = "TRUE";
                    }
                    else if (cellText.Contains("FAIL"))
                    {
                        mergeValue1IndexStatus = "FALSE";
                    }

                    //=======[INDEX STATUS]==============
                    // 設置結果到目標工作表的單元格中 (假設 `worksheet` 已經被初始化)
                    worksheet.Cells[col, 4].Value = mergeValue1IndexStatus;
                    worksheet.Cells[col + 1, 4].Value = mergeValue1IndexStatus;

                    //--記錄 INDEX STATUS--
                    worksheet.Cells[col, row].Value = mergeValue1IndexStatus;
                    worksheet.Cells[col + 1, row].Value = mergeValue1IndexStatus;

                    // 更新列索引
                    col++;
                }
                else
                {
                    break; // 搜尋完畢退出
                }
            }
#endif
            //---------------------------------
            // 停止計時
            stopwatch.Stop();
            //duration : 程式的執行時間 
            //I10 I11 I12 ....
            worksheet.Cells[9][row] = stopwatch.ElapsedMilliseconds.ToString();

            workbook.Save();

            workbook.Close(true);
            workbook2.Close(false);
            excelApp.Quit();
            return true;
        }



        double detectRawDataSize(string pcPath, string sn)//no use now
        {
            // string ExcelOutputPath = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            string ExcelOutputPath = pcPath;
            string filePath = ExcelOutputPath + sn + ".xlsx";

            var excelApp = new Excel.Application();
            // 打開 Excel 文件
            var workbook2 = excelApp.Workbooks.Open(filePath);

            // 使用 FileInfo 來獲取文件的大小
            FileInfo fileInfo = new FileInfo(filePath);
            long fileSizeInBytes = fileInfo.Length;

            // 文件大小轉換成 KB 或 MB
            double fileSizeInKB = fileSizeInBytes / 1024.0;
            //double fileSizeInMB = fileSizeInBytes / (1024.0 * 1024.0);

            return fileSizeInKB;
        }

        bool shutterRotaionAngle(string filePath)
        {
#if false
            // filePath = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";

            // 逐行讀取文件內容
            //string filePath = "path/to/your/file.txt";
            string[] fileLines = File.ReadAllLines(filePath);
            //byte[] fileLines = File.ReadAllBytes(filePath);

            List<int> resultList = new List<int>();
            int[] intValue = new int[6];
            int cnt0 = 0;
            foreach (string line in fileLines)
            {
                string[] hexValues = line.Split(' ');  // 將每行的16進位值分開
                foreach (string hex in hexValues)
                {
                    intValue[cnt0] = Convert.ToInt32(hex, 16);  // 將16進位值轉換為整數
                    //resultList.Add(intValue);
                    cnt0++;
                }
            }
            /*
                0x40    0x68
                0x22    0xc3
                0x40    0x6a
            -------------------
                30(Dec) 91/106(Dec)
                x0.7=21   x0.7=63
             */
#endif
            // 假設 fileLines 是從文件讀取的行數組
            string[] fileLines = System.IO.File.ReadAllLines(filePath);

            // 初始化 intValue 數組時，考慮可能的最大值（例如，每行最多有16個16進位數字）
            int estimatedMaxHexValues = fileLines.Length * 16;
            int[] intValue = new int[estimatedMaxHexValues > 0 ? estimatedMaxHexValues : 1]; // 如果估計值為0，則至少創建一個元素的數組
            int cnt0 = 0;

            if (fileLines.Length == 0)
            {
                errotStatus = "The file is empty.";
                return false; // 或者 throw new Exception("File is empty.");
            }

            foreach (string line in fileLines)
            {
                if (string.IsNullOrWhiteSpace(line)) continue; // 跳過空白行

                string[] hexValues = line.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);  // 移除空白項
                foreach (string hex in hexValues)
                {
                    if (string.IsNullOrWhiteSpace(hex)) continue; // 跳過空白或無效的16進位字符串

                    // 確保不超出 intValue 的範圍
                    if (cnt0 < intValue.Length)
                    {
                        try
                        {
                            intValue[cnt0] = Convert.ToInt32(hex, 16);  // 將16進位值轉換為整數
                            cnt0++;
                        }
                        catch (FormatException)
                        {
                            // 處理無效的16進位格式
                            Console.WriteLine($"Invalid hex format: {hex}");
                        }
                        catch (OverflowException)
                        {
                            // 處理數值溢出
                            Console.WriteLine($"Hex value {hex} is out of range for an Int32.");
                        }
                    }
                    else
                    {
                        // 如果超出預估的最大值，發出警告並停止處理
                        Console.WriteLine("Warning: More hex values than expected. Stopping conversion.");
                        break;
                    }
                }

                // 如果這裡 break，可以跳出外層循環
                if (cnt0 >= intValue.Length) break;
            }

            // 檢查是否有任何有效的數據被讀取
            if (cnt0 == 0)
            {
                errotStatus = "No valid hexadecimal values were found in the file.";
                return false;
            }
            /*
        0x40    0x68
        0x22    0xc3
        0x40    0x6a
    -------------------
        30(Dec) 91/106(Dec)
        x0.7=21   x0.7=63
     */
            // 這裡可以繼續使用 intValue 或 cnt0 來進行後續的邏輯處理
            // short 1stValue = 

            // h+l  (01 23 45)
            float value_1st = ((intValue[0] << 8) + intValue[1]) / 100 - 180;
            float value_2nd = ((intValue[2] << 8) + intValue[3]) / 100 - 180;
            float value_3rd = ((intValue[4] << 8) + intValue[5]) / 100 - 180;

            //==== 顯示角度  ====

            // 擷取檔案名稱（不含副檔名）
            string fileNameWithoutExtension = System.IO.Path.GetFileNameWithoutExtension(filePath);


            string strShutterRotaionAngle = fileNameWithoutExtension + " Rotaion Angle \n";
            string strRatation = "";
            strRatation = "value_1st = " + value_1st.ToString() + " degree" + "\n" +
                          "value_2nd = " + value_2nd.ToString() + " degree" + "\n" +
                          "value_3rd = " + value_3rd.ToString() + " degree" + "\n";

            //SetMsg(strShutterRotaionAngle + strRatation, UDFs.UDF.COLOR.WORK2);
            savelogs(strShutterRotaionAngle + strRatation);


            // 這裡可以繼續使用 intValue 或 cnt0 來進行後續的邏輯處理


            if ((value_1st - value_2nd) > -70 && (value_1st - value_2nd) < 70)
            {
                errotStatus = "shuter noise fail";
                return false;
            }
            else if ((value_2nd - value_3rd) > -70 && (value_2nd - value_3rd) < 70)
            {
                errotStatus = "shuter noise fail";
                return false;
            }
            else
            {
                //errotStatus = "shuter noise fail";
                return true;
            }


            /*
                if (intValue[0] == intValue[2] && intValue[1] == intValue[3]  ||
                intValue[2] == intValue[4] && intValue[3] == intValue[5]  
               // intValue[0] == intValue[4] && intValue[1] == intValue[5]
                )
                {
                    //SetMsg("shuter noise fail", UDFs.UDF.COLOR.FAIL);
                    errotStatus = "shuter noise fail";
                    return false;
                }
            */
            // return true;
        }
        public bool CheckFpsFile(string filePath, out string errotStatus)
        {
            errotStatus = ""; // 初始化錯誤狀態

            // 讀取文件內容
            string[] fileLines = System.IO.File.ReadAllLines(filePath);

            // 檢查文件是否為空或只包含空白行
            if (fileLines.Length == 0 || fileLines.All(string.IsNullOrWhiteSpace))
            {
                errotStatus = "The file is empty or contains only whitespace.";
                return false; // 或者 throw new Exception(errotStatus);
            }

            // 如果文件至少有一行不是空白的，則認為是有效的
            errotStatus = ""; // 清空錯誤狀態，因為文件通過了基本的有效性檢查

            //2024/10/10 add
            //顯示fps.txt的所有內容
            foreach (string fileLine in fileLines)
            {
                if (fileLine != "")
                {
                    //SetMsg(fileLine + "\n\r", UDFs.UDF.COLOR.WORK2);
                    savelogs(fileLine + "\n\r");
                }
            }

            return true;
        }
        bool fpsTxtValueCheck(string filePath)
        {

            // filePath = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            //string filePath = "path/to/your/fps.txt";
            string errorStatus;
            bool isValid = CheckFpsFile(filePath, out errorStatus);

            if (isValid)
            {
                savelogs("The file(fps.txt) check OK");//DEBUG
                //  Console.WriteLine("The file contains valid content.");
                // MessageBox.Show("The file(fps.txt) contains valid content.");
            }
            else
            {
                // Console.WriteLine($"File check failed: {errorStatus}");
                // MessageBox.Show("File(fps.txt) check failed: {errorStatus}");
                savelogs("The file(fps.txt) check failed: {errorStatus}");//DEBUG
                errotStatus = "The file(fps.txt) check failed: {errorStatus}";
                return false;
            }


            // List<int> resultList = new List<int>();



            return true;
        }
        bool tonalResultTxtValueCheck(string filePath)
        {

            // filePath = @"C:\Users\cry30\Desktop\Dixie\Code\audio_v3_2024_0819_git\audio\";
            //string filePath = "path/to/your/fps.txt";
            string errorStatus;
            bool isValid = CheckFpsFile(filePath, out errorStatus);

            if (isValid)
            {
                savelogs("The file(Tonal result.txt) check OK");//DEBUG
                //  Console.WriteLine("The file contains valid content.");
                // MessageBox.Show("The file(fps.txt) contains valid content.");
            }
            else
            {
                // Console.WriteLine($"File check failed: {errorStatus}");
                // MessageBox.Show("File(fps.txt) check failed: {errorStatus}");
                savelogs("The file(tonal result.txt) check failed: {errorStatus}");//DEBUG
                errotStatus = "The file(tonal result.txt) check failed: {errorStatus}";
                return false;
            }


            // List<int> resultList = new List<int>();



            return true;
        }
        public static string RunExternalBat(string batFilePath, string args = "")
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = "cmd.exe", // 執行批次檔必須使用 cmd
                Arguments = $"/c \"{batFilePath}\" {args}", // 使用 /c 表示執行完後關閉
                UseShellExecute = false, // 避免啟動 Shell
                RedirectStandardOutput = true, // 重定向標準輸出
                RedirectStandardError = true, // 重定向標準錯誤
                CreateNoWindow = true // 不顯示命令提示字元視窗
            };

            using (Process process = new Process())
            {
                process.StartInfo = startInfo;
                process.Start();

                // 取得標準輸出與錯誤訊息
                string output = process.StandardOutput.ReadToEnd();
                string errorOutput = process.StandardError.ReadToEnd();

                process.WaitForExit();

                if (!string.IsNullOrEmpty(errorOutput))
                {
                    // 處理錯誤訊息，例如記錄到 log
                    Console.WriteLine("Error: " + errorOutput);
                    //add
                    output += " [Error]: " + errorOutput;
                }

                return output;
            }
        }
        public static string RunExternalExe(string exePath, string args = "")
        {
            // 確保exePath存在
            if (!System.IO.File.Exists(exePath))
            {
                throw new FileNotFoundException("指定的執行檔不存在！", exePath);
            }

            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = exePath,
                Arguments = args,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true
            };

            using (Process process = new Process())
            {
                process.StartInfo = startInfo;
                process.Start();

                string output = process.StandardOutput.ReadToEnd();
                string errorOutput = process.StandardError.ReadToEnd();

                process.WaitForExit();

                if (!string.IsNullOrEmpty(errorOutput))
                {
                    output += " [Error]: " + errorOutput;
                }

                return output;
            }
        }
#if false //python
        public static string RunExternalExe(/*string exePath*/string scriptPath, string args = "")
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                /*
                FileName = exePath,
                Arguments = args,
                CreateNoWindow = true,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true*/
                FileName = "python", //或指定完整路徑 e.g. "C:\\Python39\\python.exe"
                Arguments = $"{scriptPath} {args}",
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true
            };

            using (Process process = new Process())
            {
                process.StartInfo = startInfo;
                process.Start();

                // 取得標準輸出與錯誤訊息
                string output = process.StandardOutput.ReadToEnd();
                string errorOutput = process.StandardError.ReadToEnd();

                process.WaitForExit();

                if (!string.IsNullOrEmpty(errorOutput))
                {
                    // 可以在這裡處理錯誤訊息
                    //add
                    output += " [Error]: " + errorOutput;
                }

                return output;
            }
        }
#endif
        bool check_Shutter_1_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            string sourceTonal_ch1 = @"D:\Dixie AV bar test\Shutter_1\output\ch1_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                MessageBox.Show(sn + ".ch1_a_weighted.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] " + sn + ".ch1_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }
            //string destinationTonal_ch1 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";

            //SetMsg("copy Shutter_1 wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);

            //File.Copy(sourceTonal_ch1, destinationTonal_ch1, true); // 如果目标文件已存在，则覆盖它
            // Shutter_1 ch2
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch2_a_weighted.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Tonal ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_ch2, @"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它

            // Shutter_1 ch3
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch3_a_weighted.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_ch3, @"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它

            // Shutter_1 ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch4_a_weighted.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                // string ftpUrl_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_ch4, @"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            // Shutter_1 ch5
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch5_a_weighted.wav not find");
                //SetMsg("[A20N8] Shutter_1 ch5_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_ch5, @"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            // Shutter_1 ch6                                                                                                                                                                                                  // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch6_a_weighted.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_ch6, @"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }


            // Shutter_1 ch1 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch1_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch1_a_weighted_plus_51db.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_51db_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch1, @"D:\Dixie AV bar test\Shutter_1\output\ch1_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch1_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它

            // Shutter_1 ch2 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch2_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch2, @"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch2_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_1 ch3 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch3_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch3, @"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它

            // Shutter_1 ch4 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch4_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch4, @"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch4_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }
            // Shutter_1 ch5 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch5_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch5, @"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_1 ch6 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_1 ch6_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N8] Shutter_1 ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch6, @"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Shutter_1\output\ch6_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            if (UploadFile_boolValue == false)
            {
                // SetMsg(, UDF.COLOR.FAIL);
                string msgg = "[A20N8] UploadFile fail - check_Shutter_1_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }
        bool check_Shutter_2_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            string sourceTonal_ch1 = @"D:\Dixie AV bar test\Shutter_2\output\ch1_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch1 wav file  not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N9] Shutter_2 ch1 wav file  not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string destinationTonal_ch1 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";

                SetMsg("copy Shutter_2 wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);

                //File.Copy(sourceTonal_ch1, destinationTonal_ch1, true); // 如果目标文件已存在，则覆盖它
                // string ftpUrl_Tonal_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_Tonal_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }

            // Shutter_2 ch2
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch2_a_weighted.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_Tonal_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch2, @"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch3
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch3_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch3_a_weighted.wav not find");
                // SetMsg("[A20N9] Shutter_2 ch3_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9]Shutter_2 ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_Tonal_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch3, @"D:\Dixie AV bar test\Shutter_2\output\ch3_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch3_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch4_a_weighted.wav not find");
                // SetMsg("[A20N9] Shutter_2 ch4_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_Tonal_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch4, @"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch5
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch5_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch5_a_weighted.wav not find");
                // SetMsg("[A20N9] Shutter_2 ch5_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N9] Shutter_2 ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_Tonal_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch5, @"D:\Dixie AV bar test\Shutter_2\output\ch5_a_weighted.wav", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch5_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            // Shutter_2 ch6                                                                                                                                                                                                  // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch6_a_weighted.wav not find");
                // SetMsg("[A20N9] Shutter_2 ch6_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_Tonal_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch6, @"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch1 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch1_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch1_a_weighted_plus_51db.wav not find");
                //SetMsg("[A20N9] Shutter_2 ch1_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                // string ftpUrl_51db_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch1, @"D:\Dixie AV bar test\Shutter_2\output\ch1_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch1_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch2 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch2_a_weighted_plus_51db.wav not find");
                //SetMsg("[A20N9] Shutter_2 ch2_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch2, @"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch2_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch3 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_1\output\ch3_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch3_a_weighted_plus_51db.wav not find");
                //SetMsg("[A20N9] Shutter_2 ch3_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch3, @"D:\Dixie AV bar test\Shutter_2\output\ch3_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch3_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch4 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch4_a_weighted_plus_51db.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_51db_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch4, @"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch4_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch5 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch5_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch5_a_weighted_plus_51db.wav not find");
                //SetMsg("[A20N9] Shutter_2 ch5_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_51db_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch5, @"D:\Dixie AV bar test\Shutter_2\output\ch5_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch5_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Shutter_2 ch6 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Shutter_2 ch6_a_weighted_plus_51db.wav not find");
                // SetMsg("[A20N9] Shutter_2 ch6_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N9] Shutter_2 ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                // string ftpUrl_51db_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_51db_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_51db_ch6, @"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Shutter_2\output\ch6_a_weighted_plus_51db.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav", true); // 如果目标文件已存在，则覆盖它
            }
            if (UploadFile_boolValue == false)
            {
                // SetMsg("[A20N9] UploadFile fail", UDF.COLOR.FAIL);
                string msgg = "[A20N9] UploadFile fail - check_Shutter_2_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;

                savelogs(strUploadFileErrMsg);
            }
            return true;
        }

        bool check_Tonal_noise_analyze(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            string sourceTonal_ch1 = @"D:\Dixie AV bar test\Tonal\Tonal_output\ch1_a_weighted.png";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                //MessageBox.Show(sn + ".xlsx not find");
                string msgg = @"[A20N7] \Tonal\Tonal_output\ch1_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string destinationTonal_ch1 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.png";

                SetMsg("analyze Tonal noise file to server,please wait ...", UDFs.UDF.COLOR.WORK);
                //string ftpUrl_Tonal_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.png";
                string ftpUrl_Tonal_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch1, sourceTonal_ch1, ftpUsername, ftpPassword);
            }
            //File.Copy(sourceTonal_ch1, destinationTonal_ch1, true); // 如果目标文件已存在，则覆盖它
            // Tonal ch2
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch2_a_weighted.png") == false)//查看文件是否存在
            {
                // MessageBox.Show("Tonal ch2_a_weighted.wav not find");
                string msgg = @"[A20N7] \Tonal\Tonal_output\ch2_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.png";
                string ftpUrl_Tonal_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch2, @"D:\Dixie AV bar test\Tonal\Tonal_output\ch2_a_weighted.png", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch2_a_weighted.png", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.png", true); // 如果目标文件已存在，则覆盖它

            // Tonal ch3
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch3_a_weighted.png") == false)//查看文件是否存在
            {
                //MessageBox.Show("Tonal ch3_a_weighted.wav not find");

                string msgg = @"[A20N7] \Tonal\Tonal_output\ch3_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.png";
                string ftpUrl_Tonal_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch3, @"D:\Dixie AV bar test\Tonal\Tonal_output\ch3_a_weighted.png", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch3_a_weighted.png", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.png", true); // 如果目标文件已存在，则覆盖它
            }
            // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch4_a_weighted.png") == false)//查看文件是否存在
            {
                //MessageBox.Show("Tonal ch4_a_weighted.wav not find");

                string msgg = @"[A20N7] \Tonal\Tonal_output\ch4_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch4= "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.png";
                string ftpUrl_Tonal_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch4, @"D:\Dixie AV bar test\Tonal\Tonal_output\ch4_a_weighted.png", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch4_a_weighted.png", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.png", true); // 如果目标文件已存在，则覆盖它
            // Tonal ch5
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch5_a_weighted.png") == false)//查看文件是否存在
            {
                //MessageBox.Show("Tonal ch5_a_weighted.wav not find");


                string msgg = @"[A20N7] \Tonal\Tonal_output\ch5_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.png";
                string ftpUrl_Tonal_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch5, @"D:\Dixie AV bar test\Tonal\Tonal_output\ch5_a_weighted.png", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch5_a_weighted.png", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.png", true); // 如果目标文件已存在，则覆盖它
            }
            // Tonal ch6                                                                                                                                                                                                  // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch6_a_weighted.png") == false)//查看文件是否存在
            {
                //MessageBox.Show("Tonal ch6_a_weighted.wav not find");
                string msgg = @"[A20N7] \Tonal\Tonal_output\ch6_a_weighted.png not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.png";
                string ftpUrl_Tonal_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.png";
                UploadFile(ftpUrl_Tonal_ch6, @"D:\Dixie AV bar test\Tonal\Tonal_output\ch6_a_weighted.png", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\ch6_a_weighted.png", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.png", true); // 如果目标文件已存在，则覆盖它
            }

            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\Tonal_output\result.txt") == false)//查看文件是否存在
            {
                //MessageBox.Show("Tonal ch6_a_weighted_plus_51db.wav not find");
                string msgg = @"[A20N7] \Tonal\Tonal_output\result.txt not found";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_result = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/Tonal_output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_result.txt";
                string ftpUrl_Tonal_result = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_result.txt";
                UploadFile(ftpUrl_Tonal_result, @"D:\Dixie AV bar test\Tonal\Tonal_output\result.txt", ftpUsername, ftpPassword);
            }

            if (UploadFile_boolValue == false)
            {


                string msgg = @"[A20N7] UploadFile fail - check_Tonal_noise_analyze";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;

                savelogs(strUploadFileErrMsg);
            }
            //File.Copy(@"D:\Dixie AV bar test\Tonal\Tonal_output\result.txt", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\Tonal_output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_result.txt", true);

            if (check_result_txt(sn) == false)
            {
                boolTonalNoiseA1 = false;
                /*
                string msgg = @"check tonal result fail:";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;*/
            }

            return true;
        }
        bool check_Tonal_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            string sourceTonal_ch1 = @"D:\Dixie AV bar test\Tonal\output\ch1_a_weighted.wav";
            if (System.IO.File.Exists(sourceTonal_ch1) == false)//查看文件是否存在
            {
                MessageBox.Show(sn + ".ch1_a_weighted not find");

                string msgg = "[A20N6]" + sn + ".ch1_a_weighted not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string destinationTonal_ch1 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";

                SetMsg("copy xlsx file to server,please wait ...", UDFs.UDF.COLOR.WORK);

                //string ftpUrl_Tonal_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                string ftpUrl_Tonal_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch1, @"D:\Dixie AV bar test\Tonal\output\ch1_a_weighted.wav", ftpUsername, ftpPassword);
            }

            //File.Copy(sourceTonal_ch1, destinationTonal_ch1, true); // 如果目标文件已存在，则覆盖它
            // Tonal ch2
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch2_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch2_a_weighted.wav not find");


                string msgg = "[A20N6] Tonal ch2_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                string ftpUrl_Tonal_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch2, @"D:\Dixie AV bar test\Tonal\output\ch2_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\output\ch2_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Tonal ch3
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch3_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch3_a_weighted.wav not find");

                string msgg = "[A20N6] Tonal ch3_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                string ftpUrl_Tonal_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch3, @"D:\Dixie AV bar test\Tonal\output\ch3_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\output\ch3_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch4_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch4_a_weighted.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N6] Tonal ch4_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                string ftpUrl_Tonal_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch4, @"D:\Dixie AV bar test\Tonal\output\ch4_a_weighted.wav", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Tonal\output\ch4_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            // Tonal ch5
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch5_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch5_a_weighted.wav not find");
                // SetMsg("", UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N6] Tonal ch5_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                string ftpUrl_Tonal_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch5, @"D:\Dixie AV bar test\Tonal\output\ch5_a_weighted.wav", ftpUsername, ftpPassword);
            }
            //File.Copy(@"D:\Dixie AV bar test\Tonal\output\ch5_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            // Tonal ch6                                                                                                                                                                                                  // Tonal ch4
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch6_a_weighted.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch6_a_weighted.wav not find");
                // SetMsg("[A20N6] Tonal ch6_a_weighted.wav not find", UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N6] Tonal ch6_a_weighted.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                // string ftpUrl_Tonal_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                string ftpUrl_Tonal_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav";
                UploadFile(ftpUrl_Tonal_ch6, @"D:\Dixie AV bar test\Tonal\output\ch6_a_weighted.wav", ftpUsername, ftpPassword);
                //File.Copy(@"D:\Dixie AV bar test\Tonal\output\ch6_a_weighted.wav", @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted.wav", true); // 如果目标文件已存在，则覆盖它
            }

            // Tonal ch1 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch1_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch1_a_weighted_plus_51db.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N6] Tonal ch1_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                // string ftpUrl_Tonal_51db_ch1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch1_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch1, @"D:\Dixie AV bar test\Tonal\output\ch1_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }

            // Tonal ch2 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch2_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch2_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N6] Tonal ch2_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_Tonal_51db_ch2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch2_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch2, @"D:\Dixie AV bar test\Tonal\output\ch2_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }
            // Tonal ch3 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch3_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch3_a_weighted_plus_51db.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N6] Tonal ch3_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //  return false;
            }
            else
            {
                //string ftpUrl_Tonal_51db_ch3 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch3_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch3, @"D:\Dixie AV bar test\Tonal\output\ch3_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }

            // Tonal ch4 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch4_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch4_a_weighted_plus_51db.wav not find");
                //SetMsg("[A20N6] Tonal ch4_a_weighted_plus_51db.wav not find", UDFs.UDF.COLOR.FAIL);

                string msgg = "[A20N6] Tonal ch4_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_51db_ch4 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch4_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch4, @"D:\Dixie AV bar test\Tonal\output\ch4_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }

            // Tonal ch5 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch5_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch5_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N6] Tonal ch5_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_51db_ch5 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch5_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch5, @"D:\Dixie AV bar test\Tonal\output\ch5_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }

            // Tonal ch6 plus_51db
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\output\ch6_a_weighted_plus_51db.wav") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal ch6_a_weighted_plus_51db.wav not find");
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N6] Tonal ch6_a_weighted_plus_51db.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_51db_ch6 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/output/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                string ftpUrl_Tonal_51db_ch6 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\output\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_ch6_a_weighted_plus_51db.wav";
                UploadFile(ftpUrl_Tonal_51db_ch6, @"D:\Dixie AV bar test\Tonal\output\ch6_a_weighted_plus_51db.wav", ftpUsername, ftpPassword);
            }
            if (System.IO.File.Exists(@"D:\Dixie AV bar test\Tonal\fps.txt") == false)//查看文件是否存在
            {
                MessageBox.Show("Tonal fps.txt not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = "[A20N6] Tonal fps.txt not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string ftpUrl_Tonal_fps = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_fps.txt";
                string ftpUrl_Tonal_fps = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_fps.txt";
                UploadFile(ftpUrl_Tonal_fps, @"D:\Dixie AV bar test\Tonal\fps.txt", ftpUsername, ftpPassword);
            }

            if (UploadFile_boolValue == false)
            {
                //SetMsg(, UDF.COLOR.FAIL);
                string msgg = "[A20N6] UploadFile fail - check_Tonal_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;

                savelogs(strUploadFileErrMsg);
            }

            return true;
        }
        bool check_wav_data(string sn)
        {
            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            //string sourceFile_mic = @"D:\Dixie AV bar test\Mic\mic.wav";

            //if (System.IO.File.Exists(sourceFile_mic) == false)//查看文件是否存在
            //{
            //    //MessageBox.Show("mic.wav not find");
            //    SetMsg(@"D:\Dixie AV bar test\Mic\mic.wav not find", UDFs.UDF.COLOR.FAIL);
            //    return false;
            //}
            //string ftpUrl_MIC_mic = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Mic/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_mic.wav";
            //UploadFile(ftpUrl_MIC_mic, @"D:\Dixie AV bar test\Mic\mic.wav", ftpUsername, ftpPassword);


            string sourceFile_mi = @"D:\Dixie AV bar test\Mic\mi.wav";
            if (System.IO.File.Exists(sourceFile_mi) == false)//查看文件是否存在
            {
                // SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A20N5] D:\Dixie AV bar test\Mic\mi.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                SetMsg("copy mi.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK2);
                //string ftpUrl_MIC_mi = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Mic/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_mi.wav";
                string ftpUrl_MIC_mi = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Mic\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_mi.wav";
                UploadFile(ftpUrl_MIC_mi, @"D:\Dixie AV bar test\Mic\mi.wav", ftpUsername, ftpPassword);
            }

            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(500);


            string sourceFile_tx = @"D:\Dixie AV bar test\Mic\tx.wav";
            if (System.IO.File.Exists(sourceFile_tx) == false)//查看文件是否存在
            {
                //MessageBox.Show("tx1.wav not find");
                //  SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = @"[A20N5] D:\Dixie AV bar test\Mic\tx1.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string ftpUrl_MIC_tx = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Mic/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_tx.wav";
                string ftpUrl_MIC_tx = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Mic\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_tx.wav";
                UploadFile(ftpUrl_MIC_tx, @"D:\Dixie AV bar test\Mic\tx.wav", ftpUsername, ftpPassword);
                //string destinationFile_tx = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Mic\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_tx.wav";
            }
            //SetMsg("copy tx.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK2);
            //File.Copy(sourceFile_tx, destinationFile_tx, true); // 如果目标文件已存在，则覆盖它

            /*
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            string sourceFile_Shutter_1 = @"D:\Dixie AV bar test\Shutter_1\Shutter_1.wav";

            if (System.IO.File.Exists(sourceFile_Shutter_1) == false)//查看文件是否存在
            {
                //MessageBox.Show("Shutter_1.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = @"[A20N5] D:\Dixie AV bar test\Shutter_1\Shutter_1.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string destinationFile_Shutter_1 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_1\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_1.wav";
                SetMsg("copy Shutter_1.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);
                //File.Copy(sourceFile_Shutter_1, destinationFile_Shutter_1, true); // 如果目标文件已存在，则覆盖它

                //string ftpUrl_Shutter_1 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_1/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_1.wav";
                string ftpUrl_Shutter_1 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_1.wav";
                UploadFile(ftpUrl_Shutter_1, @"D:\Dixie AV bar test\Shutter_1\Shutter_1.wav", ftpUsername, ftpPassword);
                //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            }
            */
            /*
            string sourceFile_Shutter_2 = @"D:\Dixie AV bar test\Shutter_2\Shutter_2.wav";

            if (System.IO.File.Exists(sourceFile_Shutter_2) == false)//查看文件是否存在
            {
                //MessageBox.Show("Shutter_2.wav not find");
                // SetMsg(, UDFs.UDF.COLOR.FAIL);

                string msgg = @"[A20N5] D:\Dixie AV bar test\Shutter_2\Shutter_2.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                // return false;
            }
            else
            {
                //string destinationFile_Shutter_2 = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Shutter_2\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_2.wav";
                SetMsg("copy Shutter_2.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK2);

                //string ftpUrl_Shutter_2 = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Shutter_2/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_2.wav";
                string ftpUrl_Shutter_2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Shutter_2.wav";
                UploadFile(ftpUrl_Shutter_2, @"D:\Dixie AV bar test\Shutter_2\Shutter_2.wav", ftpUsername, ftpPassword);
            }
            */
            //File.Copy(sourceFile_Shutter_2, destinationFile_Shutter_2, true); // 如果目标文件已存在，则覆盖它
            /*
            //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
            string sourceFile_Tonal = @"D:\Dixie AV bar test\Tonal\tonal.wav";

            if (System.IO.File.Exists(sourceFile_Tonal) == false)//查看文件是否存在
            {
                //SetMsg(, UDFs.UDF.COLOR.FAIL);
                string msgg = @"[A20N5] D:\Dixie AV bar test\Tonal\Tonal.wav not find";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
                //return false;
            }
            else
            {
                //string destinationFile_Tonal = @"\\10.2.100.27\Logi_Dixie_Data\AV_BAR_AP\Tonal\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Tonal.wav";
                SetMsg("copy Tonal.wav file to server,please wait ...", UDFs.UDF.COLOR.WORK);
                //string ftpUrl_Tonal = "ftp://10.2.100.73/Logi_data/DIXIE-A1-MIC/Tonal/" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Tonal.wav";
                string ftpUrl_Tonal = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Tonal\" + sn + "_A1-MIC_" + sYMD + "_" + sHour + "_Tonal.wav";
                UploadFile(ftpUrl_Tonal, @"D:\Dixie AV bar test\Tonal\tonal.wav", ftpUsername, ftpPassword);
            }
            */
            //.Copy(sourceFile_Tonal, destinationFile_Tonal, true); // 如果目标文件已存在，则覆盖它

            if (UploadFile_boolValue == false)
            {
                // SetMsg("[A20N5] UploadFile fail", UDF.COLOR.FAIL);
                string msgg = "[A20N5] UploadFile fail - check_wav_data";
                SetMsg(msgg, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;

                // return false;
                savelogs(strUploadFileErrMsg);
            }
            return true;
        }

        public bool SEN66_Test(string sen66SourcePath)
        {
            DllResult dllResult = new DllResult();
            //關鍵字
            //dllResult = LogiUtility.SEN66Log(@"C:\Dixie_optput\2438AP0CHB68_SNE66_2024-9-16-18-14-30.txt", null, null, null, null,",");
            dllResult = LogiUtility.SEN66Log(sen66SourcePath, null, null, null, null, ",");
            //txt Log  
            SetMsg(dllResult.NormalMsg + "\n", UDFs.UDF.COLOR.WORK);
            if (dllResult.State == TestStatus.NG)
            {
                SetMsg("[A20N5]" + dllResult.ErrMsg + "\n", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            //=====

            return true;
        }

        public bool CpuTemperature_Test(string cpuTempSourcePath)
        {
            DllResult dllResult = new DllResult();

            //=====
            // dllResult =LogiUtility.cpuTemperatureDetect(@"C:\Dixie_optput\P0S0007_cpuTemp_2024-9-17-18-24-3.txt", null, null, null, null, ",");
            dllResult = LogiUtility.cpuTemperatureDetect(cpuTempSourcePath, null, null, null, null, ",");

            //txt Log  
            SetMsg(dllResult.NormalMsg + "\n", UDFs.UDF.COLOR.WORK);
            if (dllResult.State == TestStatus.NG)
            {
                SetMsg("[A21]" + dllResult.ErrMsg + "\n", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }

        public bool SEN66_TestCatAdb(string sen66SourcePath)
        {
            DllResult dllResult = new DllResult();
            //關鍵字
            //dllResult = LogiUtility.SEN66Log(@"C:\Dixie_optput\2438AP0CHB68_SNE66_2024-9-16-18-14-30.txt", null, null, null, null,",");
            //dllResult = LogiUtility.SEN66Log(sen66SourcePath, null, null, null, null, ",");
            dllResult = LogiUtility.SEN66LogAdbCat(sen66SourcePath, null, null, null, null, ",");

            //txt Log  
            SetMsg(dllResult.NormalMsg + "\n", UDFs.UDF.COLOR.WORK);
            if (dllResult.State == TestStatus.NG)
            {
                SetMsg("[A22]" + dllResult.ErrMsg + "\n", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            //=====

            return true;
        }

        public bool CpuTemperature_TestCatAdb(string cpuTempSourcePath)
        {
            DllResult dllResult = new DllResult();

            //=====
            // dllResult =LogiUtility.cpuTemperatureDetect(@"C:\Dixie_optput\P0S0007_cpuTemp_2024-9-17-18-24-3.txt", null, null, null, null, ",");
            //dllResult = LogiUtility.cpuTemperatureDetect(cpuTempSourcePath, null, null, null, null, ",");
            dllResult = LogiUtility.cpuTemperatureDetectAdbCat(cpuTempSourcePath, null, null, null, null, ",");
            //txt Log  
            SetMsg(dllResult.NormalMsg + "\n", UDFs.UDF.COLOR.WORK);
            if (dllResult.State == TestStatus.NG)
            {
                SetMsg("[A22]" + dllResult.ErrMsg + "\n", UDFs.UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }


        public void SEN66_CpuTempRature_Test_Function()
        {

            string directoryPath = @"C:\Dixie_optput\";


            // 偵測包含特定字串的檔案
            string searchSen66Pattern = "*SNE66*.txt";  // 偵測檔案名中包含 "MIC" 的檔案
            string[] txtFilesSen66 = Directory.GetFiles(directoryPath, searchSen66Pattern);
            string searchCpuTempraturePattern = "*cpuTemp*.txt";  // 偵測檔案名中包含 "MIC" 的檔案
            string[] txtFilesCpuT = Directory.GetFiles(directoryPath, searchCpuTempraturePattern);

            if (txtFilesSen66.Length == 0 || txtFilesCpuT.Length == 0)
            {
                // Console.WriteLine("沒有找到包含關鍵字的txt 檔案。");
                //return;
                SetMsg("[A21]沒有找到包含關鍵字的txt 檔案。", UDFs.UDF.COLOR.FAIL);
                return;
            }
            foreach (string sourceFilePath in txtFilesSen66)
            {
                SetMsg("name: " + sourceFilePath + "\n", UDFs.UDF.COLOR.WORK);
                SEN66_Test(sourceFilePath);
            }
            foreach (string sourceFilePath in txtFilesCpuT)
            {
                SetMsg("name: " + sourceFilePath + "\n", UDFs.UDF.COLOR.WORK);
                CpuTemperature_Test(sourceFilePath);
            }
        }
        public bool SEN66_CpuTempRatureCatAdb_Test_Function()
        {
            /*
        adb shell 'for file in /sdcard/Download/report/*SNE66*.txt; do cat $file; done' 
        adb shell 'for file in /sdcard/Download/report/*cpuTemp*.txt; do cat $file; done' 


       adb shell cat /sdcard/Download/command_ack*.txt | grep "command"
       adb shell cat /sdcard/Download/report/ 

       RunAdbCmd(Application.StartupPath + @"\barra_fud.bat", out ack);
       RunAdbCmd("adb shell am startservice -n com.amtran.factory/.FactoryService --es Action SetFactoryMode --ez setMode 1", out ack, 1);
       RunAdbCmd(  "adb shell cat /sdcard/Download/command_ack.txt", out ack,0);
       if (ResultCheck(ack, "FactoryMode=1") == false)
       {
           SetMsg("Err:" + ack, UDF.COLOR.FAIL);
           SetMsg("Factory mode on fail!", UDF.COLOR.FAIL);
           if (iRetryTime > 2)
               return false;
           else
           {
               iRetryTime++;
               goto FactMode;
           }
       }
*/
            string ack;
            RunAdbCmd("adb shell for file in /sdcard/Download/report/*SNE66*.txt; do cat $file; done", out ack);


            //RunAdbCmd("adb shell ls", out ack);
            //RunAdbCmd("adb 'for file in /sdcard/Download/report/*SNE66*.txt; do cat $file; done'", out ack);
            //adb shell 'for file in /sdcard/Download/*SNE66*.txt; do cat $file; done'
            //===============

            //TODO:2024/10/15

            SetMsg("SEN66_Test" + "\n", UDFs.UDF.COLOR.WORK);
            //SEN66_Test(ack);
            if (SEN66_TestCatAdb(ack) == false)
            {
                // boolValue = false;
                return false;
            }

            RunAdbCmd("adb shell for file in /sdcard/Download/report/*cpuTemp*.txt; do cat $file; done", out ack);

            SetMsg("CpuTemperature_Test: " + "\n", UDFs.UDF.COLOR.WORK);
            //CpuTemperature_Test(ack);
            if (CpuTemperature_TestCatAdb(ack) == false)
            {
                // boolValue = false;
                return false;
            }
            return true;
        }
        //====
        //---

    }
}
