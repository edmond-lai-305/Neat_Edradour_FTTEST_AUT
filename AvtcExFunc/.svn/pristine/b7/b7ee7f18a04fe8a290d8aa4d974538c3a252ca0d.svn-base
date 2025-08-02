using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.Remoting.Metadata;
using System.Text;
using System.Threading.Tasks;
using static System.Net.Mime.MediaTypeNames;
using CommonDefine;
using System.Threading;
using System.Text.RegularExpressions;
using System.Collections;

namespace AvtcExFunc {
    //public delegate void CommandLienEventHandler(object sender, DataReceivedEventArgs e);
    public class CommandUtility {
        //EventIgnoreFlag]
        //public static event Action<object, DataReceivedEventArgs> NormalCallback;
        //public static CommandLienEventHandler NormalCallback;
        //[EventIgnoreFlag]
        //public static event Action<object, DataReceivedEventArgs> ErrorCallback;
        //public static CommandLienEventHandler ErrorCallback;
        [EventIgnoreFlag]
        private static bool ProcessExit = false;

        [EventIgnoreFlag]
        public static bool isStop = false;

        [EventIgnoreFlag]
        private static List<string> NormalMsg = new List<string>();
        [EventIgnoreFlag]
        private static List<string> ErrMsg = new List<string>();
        //[EventIgnoreFlag]
        //private static Process BeginProcess = new Process();
        private static string GetString(object cmd) {
            string command = "";

            Type tpe = cmd.GetType();
            if (tpe.Name == "String") {
                command = cmd as string;
            } else if (tpe.IsArray) {
                Array arrTemp = cmd as Array;
                for (int idx = 0; idx < arrTemp.Length; idx++) {
                    command += arrTemp.GetValue(idx) + " ";
                }
            }
            return command;
        }

        [Description("Call command line")]
        public static DllResult CommandLine(
            [Description("ack message")] ref string ack,
            [Description("command by string or string array")] object cmd,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            ack = "";
            string command = GetString(cmd);
            DllResult result = new DllResult();
            try {
                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + command; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.RedirectStandardError = true;
                process.Start();

                //process.BeginOutputReadLine();
                //process.BeginErrorReadLine();

                if (process.WaitForExit(ackTimeOut)) {//"iperf3: 1 file pushed, 0 skipped. 64.2 MB/s (106656 bytes in 0.002s)\r\nadb: error: failed to copy 'iperf3' to '/vendor/bin/iperf3': remote couldn't create file: Permission denied\r\n"
                    ack = process.StandardOutput.ReadToEnd().TrimEnd();

                    string errMsg = process.StandardError.ReadToEnd().TrimEnd();
                    if (!ignoreErr) {
                        result.NormalMsg = $"Cmd({command}), Ack:{ack}";
                        result.ErrMsg = errMsg;
                    } else
                        result.NormalMsg = $"Cmd({command}), Ack:{ack}, ignore Err{errMsg}";
                    result.State = string.IsNullOrEmpty(result.ErrMsg) ? TestStatus.OK : TestStatus.NG;
                } else if (ignoreTimeout) {
                    result.NormalMsg = $"Cmd({command}), ignore timeout";
                    result.State = TestStatus.OK;
                } else
                    result = new DllResult($"Command excute timout, Cmd:{command}");

            } catch (Exception e) {
                result.ErrMsg = e.Message;
            }
            return result;
        }

        [Description("Call command line will return ack and error message")]
        public static DllResult CommandLineWithMsg(
            [Description("ack message")] ref string ack,
            [Description("command by string or string array")] object cmd,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000)
        {
            ack = "";
            string command = GetString(cmd);
            DllResult result = new DllResult();
            try
            {
                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + command; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.RedirectStandardError = true;
                process.Start();

                //process.BeginOutputReadLine();
                //process.BeginErrorReadLine();

                if (process.WaitForExit(ackTimeOut))
                {//"iperf3: 1 file pushed, 0 skipped. 64.2 MB/s (106656 bytes in 0.002s)\r\nadb: error: failed to copy 'iperf3' to '/vendor/bin/iperf3': remote couldn't create file: Permission denied\r\n"
                    ack = process.StandardOutput.ReadToEnd().TrimEnd()+","+ process.StandardError.ReadToEnd().TrimEnd();

                    string errMsg = string.Empty;
                    if (!ignoreErr)
                    {
                        result.NormalMsg = $"Cmd({command}), Ack:{ack}";
                        result.ErrMsg = errMsg;
                    }
                    else
                        result.NormalMsg = $"Cmd({command}), Ack:{ack}, ignore Err{errMsg}";
                    result.State = string.IsNullOrEmpty(result.ErrMsg) ? TestStatus.OK : TestStatus.NG;
                }
                else if (ignoreTimeout)
                {
                    result.NormalMsg = $"Cmd({command}), ignore timeout";
                    result.State = TestStatus.OK;
                }
                else
                    result = new DllResult($"Command excute timout, Cmd:{command}");

            }
            catch (Exception e)
            {
                result.ErrMsg = e.Message;
            }
            return result;
        }

        [Description("Call command line")]
        public static DllResult CommandLineReturnAllMsg(
            [Description("ack message")] ref string ack,
            [Description("error message")] ref string errMsg,
            [Description("command")] string cmd,
            [Description("argument 1, empty also ok")] object arg1,
            [Description("argument 2, empty also ok")] object arg2,
            [Description("argument 3, empty also ok")] object arg3,
            [Description("argument 4, empty also ok")] object arg4,
            [Description("argument 5, empty also ok")] object arg5,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000)
        {
            ack = "";
            DllResult result = new DllResult(TestStatus.NG);
            if (cmd == null || cmd.Length == 0)
            {
                result.ErrMsg = "CommandParameter- commands is null";
                return result;
            }
            string command = cmd;
            string strTempArg = StringUtility.objectGetString(arg1);

            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg2);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg3);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg4);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg5);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";
            try
            {
                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + command; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.RedirectStandardError = true;
                process.Start();

                //process.BeginOutputReadLine();
                //process.BeginErrorReadLine();

                if (process.WaitForExit(ackTimeOut))
                {//"iperf3: 1 file pushed, 0 skipped. 64.2 MB/s (106656 bytes in 0.002s)\r\nadb: error: failed to copy 'iperf3' to '/vendor/bin/iperf3': remote couldn't create file: Permission denied\r\n"
                    ack = process.StandardOutput.ReadToEnd().TrimEnd();

                    errMsg = process.StandardError.ReadToEnd().TrimEnd();
                    if (!ignoreErr)
                    {
                        result.NormalMsg = $"Cmd({cmd}), Ack:{ack}";
                        result.ErrMsg = errMsg;
                    }
                    else
                        result.NormalMsg = $"Cmd({cmd}), Ack:{ack}, ignore Err{errMsg}";
                    result.State = string.IsNullOrEmpty(result.ErrMsg) ? TestStatus.OK : TestStatus.NG;
                }
                else if (ignoreTimeout)
                {
                    result.NormalMsg = $"Cmd({cmd}), ignore timeout";
                    result.State = TestStatus.OK;
                }
                else
                    result = new DllResult($"Command excute timout, Cmd:{cmd}");

            }
            catch (Exception e)
            {
                result.ErrMsg = e.Message;
            }
            return result;
        }


        [Description("cmd = command arg1 arg2 arg3 arg4 arg5")]
        public static DllResult CommandLineWithArgument(
            [Description("ack message")] ref string ack,
            [Description("command")] string command,
            [Description("argument 1, empty also ok")] object arg1,
            [Description("argument 2, empty also ok")] object arg2,
            [Description("argument 3, empty also ok")] object arg3,
            [Description("argument 4, empty also ok")] object arg4,
            [Description("argument 5, empty also ok")] object arg5,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            ack = "";
            DllResult result = new DllResult(TestStatus.NG);
            if (command == null || command.Length == 0) {
                result.ErrMsg = "CommandParameter- commands is null";
                return result;
            }
            string cmd = command;
            string strTempArg = StringUtility.objectGetString(arg1);

            if (strTempArg != null && strTempArg.Length > 0)
                cmd += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg2);
            if (strTempArg != null && strTempArg.Length > 0)
                cmd += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg3);
            if (strTempArg != null && strTempArg.Length > 0)
                cmd += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg4);
            if (strTempArg != null && strTempArg.Length > 0)
                cmd += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg5);
            if (strTempArg != null && strTempArg.Length > 0)
                cmd += $" {strTempArg}";

            result = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
            return result;
        }



        [Description("run once cmd then run pullCmd\r\n" +
            "Loop pull file times refer tryCnt")]
        public static DllResult CommandThenPullFileContent(
            [Description("Return array string")] ref object content,
            [Description("command string or command array")] object cmd,
            [Description("pull command")] string pullCmd,
            [Description("pull out file path, empty is OK")] string fileSavePath = "",
            [Description("every 100mS check file 1 time, default check 20 times")] int fileTryCnt = 20,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            string ack = "";
            DllResult result = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
            if (result.State == TestStatus.OK) {
                //DllResult result2 = PullFileContent(pullCmd, ref content, tryCnt, ignoreErr, ignoreTimeout, ackTimeOut);
                DllResult result2 = PullFile(ref content, pullCmd, fileSavePath, fileTryCnt, ignoreErr, ignoreTimeout, ackTimeOut);
                result.State = result2.State;
                result.NormalMsg += result2.NormalMsg;
                result.ErrMsg += result2.ErrMsg;
            }

            return result;
        }

        //[Description("run once cmd then run pullCmd\r\n" +
        //    "Loop pull file times refer tryCnt")]
        //public static DllResult LoopCommandThenPullFileContent(
        //    [Description("Return array string")] ref object content,
        //    [Description("command string or command array")] string cmd,
        //    [Description("retry count of loop")] int cmdTryCount = 100,
        //    [Description("pull command")] string pullCmd = "",
        //    [Description("pull out file path, empty is OK")] string pullSavePath = "",
        //    [Description("every 100mS check file 1 time, default check 20 times")] int fileTryCnt = 20,
        //    [Description("ignre error message")] bool ignoreErr = false,
        //    [Description("ignre timeout error")] bool ignoreTimeout = false,
        //    [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000,
        //    [Description("get value by keyword from ack, empty mean don't get keyword")] string keyword = "",
        //    [Description("compare value from ack, empty mean don't comapre ack")] string cmpValue = "")
        //{
        //    string ack = "";
        //    int idx = 0;
        //    DateTime nowTime = DateTime.Now;
        //    DllResult result = new DllResult(TestStatus.NG);
        //    if (cmd == null || cmd.Length == 0)
        //        return new DllResult("LoopCommandLine - cmd is null");

        //    for (; idx < cmdTryCount; idx++)
        //    {
        //        result = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
        //        if (result.State == TestStatus.OK)
        //        {
        //            //DllResult result2 = PullFileContent(pullCmd, ref content, tryCnt, ignoreErr, ignoreTimeout, ackTimeOut);
        //            DllResult result2 = PullFile(ref content, pullCmd, pullSavePath, fileTryCnt, ignoreErr, ignoreTimeout, ackTimeOut);
        //            result.State = result2.State;
        //            if (result2.State == TestStatus.OK)
        //            {
        //                Type tpeContent = content.GetType();
        //                if (tpeContent.IsArray || tpeContent.Name.Equals("Object"))
        //                {
        //                    if (!string.IsNullOrEmpty(keyword))
        //                    { 
        //                        foreach(var each in content as Array)
        //                        {

        //                        }
        //                    }
        //                }
        //                else
        //                {
        //                    if (!string.IsNullOrEmpty(keyword))
        //                        StringUtility.StringGetValue(ref ack2, ack, keyword);
        //                }
        //                if (!string.IsNullOrEmpty(cmpValue))
        //                    isMatch = cmpValue.Trim().Equals(ack2.Trim());
        //                else
        //                    isMatch = true;
        //                result.NormalMsg += result2.NormalMsg;
        //                break;
        //            }
                    
        //        }
        //    }

        //    if (result.State == TestStatus.OK)
        //        result.NormalMsg = $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd})";
        //    else
        //        result.ErrMsg = $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd})";

        //        return result;
        //}

        [Description("Loop pull file times refer tryCnt\r\n" +
            "actual command: pullCmd fileSavePath\r\n" +
            "pullCmd example: adb pull command_ack.txt\r\n" +
            "fileSavePath example: wifi.txt")]
        public static DllResult PullFile(
            [Description("return file content by string")] ref object content,
            [Description("pull command")] string pullCmd,
            [Description("pull out file path, empty is OK")] string fileSavePath = "",
            [Description("every 100mS check file 1 time, default check 20 times")] int fileTryCnt = 20,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("command ack timeout, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            DllResult result = new DllResult();
            if (string.IsNullOrEmpty(fileSavePath))
                fileSavePath = Path.GetFileName(pullCmd);
            else
                pullCmd += " " + fileSavePath;
            if (File.Exists(fileSavePath))
                File.Delete(fileSavePath);

            Type tpeContent = content.GetType();
            if (!(tpeContent.Name.Contains("String") || tpeContent.Name.Equals("Object")))
                return new DllResult($"content isn't string or object type");

            string ext = Path.GetExtension(fileSavePath);
            int findIdx = FileUtility.FileExtCanReadContent.FindIndex(a => a == ext);
            string ack = "";
            int idx = 0;
            isStop = false;
            for (; idx < fileTryCnt; idx++) {
                if (isStop)
                    break;
                CommandLine(ref ack, pullCmd, ignoreErr, ignoreTimeout, ackTimeOut);
                if (!File.Exists(fileSavePath)) {
                    MiscUtility.DelayMillisecond(100);
                    continue;
                }
                if (findIdx >= 0) {// need read file
                    if (tpeContent.IsArray || tpeContent.Name.Equals("Object")) {
                        content = File.ReadAllLines(fileSavePath);
                        if (content != null && ((string[])content).Length != 0) {
                            return new DllResult(TestStatus.OK, $"Cmd({pullCmd}), Ack:{ack}, Pull and read file '{fileSavePath}'");
                        }
                    } else {
                        content = File.ReadAllText(fileSavePath);
                        if (content != null && ((string)content).Length != 0) {
                            return new DllResult(TestStatus.OK, $"Cmd({pullCmd}), Ack:{ack}, Pull and read file '{fileSavePath}'");
                        }
                    }
                } else {
                    return new DllResult(TestStatus.OK, $"Cmd({pullCmd}), Ack:{ack}, Pull file '{fileSavePath}'");
                }
            }

            if (idx == fileTryCnt) {
                if (findIdx >= 0)
                    result = new DllResult($"Cmd({pullCmd}), Ack:{ack}, pull and read file '{fileSavePath}'");
                else
                    result = new DllResult($"Cmd({pullCmd}), Ack:{ack}, Pull file '{fileSavePath}'");
            }

            return result;
        }
        [Description("run two cmd then run pullCmd\r\n" +
                    "Loop pull file times refer tryCnt")]
        public static DllResult CommandThenPullJpgContent(
            [Description("Return array string")] ref object content,
            [Description("Return string")] ref string fileSavePath,
            [Description("command string or command array")] object cmd,
            [Description("command string or command array")] object cmd2,
            [Description("pull command")] string pullCmd,
            [Description("input string")] object str1 = null,
            [Description("input string")] object str2 = null,
            [Description("input string")] object str3 = null,
            [Description("input string")] object str4 = null,
            [Description("every 100mS check file 1 time, default check 20 times")] int fileTryCnt = 20,
            [Description("ignore error message")] bool ignoreErr = false,
            [Description("ignore timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            string ack = "";
            DateTime nowTime = DateTime.Now;
            DllResult result = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
            int attempts = 0;
            if (result.State == TestStatus.OK) {
                bool fileExists = false;

                // 檢查文件是否存在，直到檔案存在或超過最大嘗試次數
                while (attempts < fileTryCnt) {
                    DllResult fileCheckResult = CommandLine(ref ack, $"adb shell ls /sdcard/Download/camera_test.jpg", ignoreErr, ignoreTimeout, ackTimeOut);
                    if (fileCheckResult.State == TestStatus.OK) {
                        fileExists = true;
                        break;
                    }
                    System.Threading.Thread.Sleep(1); // 文件不存在時等待再重試
                    attempts++;
                }

                if (!fileExists) {
                    result.State = TestStatus.NG;
                    result.ErrMsg = "File not found after multiple attempts.";
                    return result;
                }

                // 開始檢查文件大小變化
                bool sizeConsistent = false;
                string previousSize = null;
                string currentSize = null;
                attempts = 0;
                isStop = false;
                // 檢查文件大小變化直到穩定
                while (attempts < fileTryCnt) {
                    if (isStop)
                        break;
                    DllResult result2 = CommandLine(ref ack, cmd2, ignoreErr, ignoreTimeout, ackTimeOut);
                    if (result2.State != TestStatus.OK) {
                        result.State = TestStatus.NG;
                        result.ErrMsg = "Error checking file size.";
                        return result;
                    }

                    currentSize = result2.ToString();
                    result.NormalMsg += $"Attempt {attempts + 1}: Current file size = {currentSize} bytes\r\n"; // 記錄檔案大小

                    // 如果檔案大小未改變，表示穩定
                    if (previousSize != null && previousSize == currentSize) {
                        sizeConsistent = true;
                        break;
                    }

                    previousSize = currentSize;
                    System.Threading.Thread.Sleep(1); // 短暫等待再檢查
                    attempts++;
                }

                if (sizeConsistent) {
                    // 設定文件保存路徑
                    fileSavePath = StringUtility.objectGetString(str1) + StringUtility.objectGetString(str2);
                    if (StringUtility.objectGetString(str3) != null) {
                        fileSavePath += StringUtility.objectGetString(str3) + StringUtility.objectGetString(str4);
                    }

                    // 執行 pull 命令
                    DllResult pullResult = PullFile(ref content, pullCmd, fileSavePath, fileTryCnt, ignoreErr, ignoreTimeout, ackTimeOut);
                    result.State = pullResult.State;
                    result.NormalMsg += pullResult.NormalMsg;
                    result.ErrMsg += pullResult.ErrMsg;
                } else {
                    result.State = TestStatus.NG;
                    result.ErrMsg = "File size did not stabilize.";
                }
            }

            if (result.State == TestStatus.OK)
                result = new DllResult(TestStatus.OK, $"*#LoopTry({attempts}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd})");
            else
                result = new DllResult($"*#LoopTry({attempts}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd})");

            return result;
        }


        [Description("only run once command then loop try read file, return content of file. \r\n" +
            "example command: adb shell getprop\r\n" +
            "example fileName: Response.txt\r\n" +
            "actual command: iperf3 cmd > Response.txt")]
        public static DllResult CommandOut2File(
            [Description("command by string or string array")] object cmd,
            [Description("file path")] string fileName,
            [Description("Return array string")] ref string[] content,
            [Description("try read file every 100mS, default check 20 times (2 seconds)")] int fileTryCnt = 20,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {

            DateTime nowTime = DateTime.Now;
            DllResult result = new DllResult();
            if (content != null && content.Length > 0) {
                Array.Clear(content, 0, content.Length);
                content = new string[0];
            }
            if (string.IsNullOrEmpty(fileName)) {
                result.State = TestStatus.NG;
                result.ErrMsg = $"\"{fileName}\" is empty";
                return result;
            }

            if (File.Exists(fileName))
                File.Delete(fileName);

            string command = GetString(cmd);

            string ack = "";
            result = CommandLine(ref ack, $"{command} > {fileName}", ignoreErr, ignoreTimeout, ackTimeOut);
            if (result.State != TestStatus.OK)
                return result;
            isStop = false;
            int idx = 0;
            for (; idx < fileTryCnt; idx++) {
                if (isStop)
                    break;
                if (!File.Exists(fileName)) {
                    MiscUtility.DelayMillisecond(100);
                    continue;
                }
                content = File.ReadAllLines(fileName);
                if (content != null && content.Length != 0)
                    break;
            }

            result.State = (content == null || content.Length == 0) ? TestStatus.NG : TestStatus.OK;
            if (result.State == TestStatus.OK) {
                string strTemp = String.Join(",", content);
                result.NormalMsg += $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Content({strTemp})";
            } else
                result.ErrMsg = $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), fileName({fileName})";

            return result;
        }

        //[Description("Call command line")]
        //public static DllResult LoopCommandLine(
        //    [Description("ack message")] ref string ack,
        //    [Description("command by string or string array")] object cmd,
        //    [Description("ignre error message")] bool ignoreErr = false,
        //    [Description("default 500mS, set -1 is represents an infinite time-out")] int ackTimeOut = 500,
        //    [Description("retry count, default 40 times")] int retryCount = 40,
        //    [Description("compare ack string")] string compareString = ""
        //    ) {
        //    ack = "";
        //    string command = GetString(cmd);
        //    DllResult result = new DllResult();
        //    try {
        //        Process process = new Process();
        //        process.StartInfo.FileName = "cmd";
        //        process.StartInfo.Arguments = " /c " + command; // " /c adb shell cat /sdcard/Download/command_ack.txt"
        //        process.StartInfo.UseShellExecute = false;
        //        process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
        //        process.StartInfo.CreateNoWindow = true;
        //        process.StartInfo.RedirectStandardOutput = true;
        //        process.StartInfo.RedirectStandardError = true;

        //        for (; retryCount > 0; retryCount--) {
        //            process.Start();
        //            if (process.WaitForExit(ackTimeOut)) {//"iperf3: 1 file pushed, 0 skipped. 64.2 MB/s (106656 bytes in 0.002s)\r\nadb: error: failed to copy 'iperf3' to '/vendor/bin/iperf3': remote couldn't create file: Permission denied\r\n"
        //                ack = process.StandardOutput.ReadToEnd().TrimEnd();
        //                string errMsg = process.StandardError.ReadToEnd().TrimEnd();
        //                ack = ack.ToLower();
        //                if (string.IsNullOrEmpty(compareString) && !string.IsNullOrEmpty(ack)) {
        //                    result.NormalMsg = $"Cmd({command}), Ack({ack})";
        //                    break;
        //                } else {
        //                    if (ack.Contains(compareString.ToLower())) {
        //                        result.NormalMsg = $"Cmd({command}), Ack({ack})";
        //                        break;
        //                    }
        //                }
        //            }
        //        }
        //        result.State = string.IsNullOrEmpty(result.NormalMsg) ? TestStatus.NG : TestStatus.OK;
        //    } catch (Exception e) {
        //        result.ErrMsg = e.Message;
        //    }
        //    return result;
        //}

        [Description("Loop execute command line")]
        public static DllResult LoopCommandLine(
            [Description("ack message")] ref string ack,
            [Description("command")] string cmd,
            [Description("argument 1, empty also ok")] object arg1,
            [Description("argument 2, empty also ok")] object arg2,
            [Description("argument 3, empty also ok")] object arg3,
            [Description("argument 4, empty also ok")] object arg4,
            [Description("argument 5, empty also ok")] object arg5,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000,
            [Description("retry count of loop")] int retryCount = 100,
            [Description("get value by keyword from ack, empty mean don't get keyword")] string keyword = "",
            [Description("compare value from ack, empty mean don't comapre ack")] string cmpValue = "")
        {
            DateTime nowTime = DateTime.Now;
            ack = "";
            DllResult result = new DllResult(TestStatus.NG);
            if (cmd == null || cmd.Length == 0)
                return new DllResult("LoopCommandLine - cmd is null");


            string command = cmd;
            string strTempArg = StringUtility.objectGetString(arg1);

            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg2);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg3);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg4);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";

            strTempArg = StringUtility.objectGetString(arg5);
            if (strTempArg != null && strTempArg.Length > 0)
                command += $" {strTempArg}";
            try
            {
                int idx = 0;
                DllResult result2 = new DllResult();
                bool isMatch = false;
                isStop = false;
                for (; idx < retryCount; idx++)
                {
                    if (isStop)
                        break;
                    result2 = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
                    if (result2.State == TestStatus.OK)
                    {
                        string ack2 = ack;
                        if (!string.IsNullOrEmpty(keyword))
                            StringUtility.StringGetValue(ref ack2, ack, keyword);

                        if (!string.IsNullOrEmpty(cmpValue))
                            isMatch = cmpValue.Trim().Equals(ack2.Trim());
                        else
                            isMatch = true;
                        if (isMatch)
                            break;
                    }
                }

                if (isMatch)
                    result = new DllResult(TestStatus.OK, $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd}), keyword:{keyword}, compare:{cmpValue}");
                else
                    result = new DllResult($"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), Cmd({cmd}), keyword:{keyword}, compare:{cmpValue}");
            }
            catch (Exception e)
            {
                result.ErrMsg = $"Cmd({cmd}), Exception:{e.Message}";
            }
            return result;
        }

        [Description("Call command line")]
        public static DllResult BeginCommandLine(
            [Description("ack message")] ref string ack,
            [Description("command by string or string array")] object cmd,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("un-use")] int ackTimeOut = 500,
            [Description("every 100mS check process finish states 1 time")] int retryCount = 40,
            [Description("compare ack string")] string compareString = ""
            ) {
            DateTime nowTime = DateTime.Now;
            ack = "";
            string command = GetString(cmd);
            DllResult result = new DllResult();
            try {
                isStop = false;
                ProcessExit = false;
                NormalMsg.Clear();
                ErrMsg.Clear();
                Process BeginProcess = new Process();
                BeginProcess.StartInfo.FileName = "cmd.exe";
                BeginProcess.StartInfo.Arguments = " /c " + command; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                BeginProcess.StartInfo.UseShellExecute = false;
                BeginProcess.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                BeginProcess.StartInfo.CreateNoWindow = true;
                BeginProcess.StartInfo.RedirectStandardOutput = true;
                BeginProcess.StartInfo.RedirectStandardError = true;

                BeginProcess.OutputDataReceived += new DataReceivedEventHandler(OnOutputDataReceived);
                BeginProcess.ErrorDataReceived += new DataReceivedEventHandler(OnErrorDataReceived);
                BeginProcess.Exited += new EventHandler(ProcessExited);
                //BeginProcess.Kill();
                BeginProcess.Start();

                BeginProcess.BeginOutputReadLine();
                BeginProcess.BeginErrorReadLine();
                int idx = 0;
                while(idx++ < ackTimeOut && !ProcessExit)
                {
                    if (isStop)
                    {
                        return new DllResult(TestStatus.UnTest, "Manual abort");
                    }
                    Thread.Sleep(100);
                }
                //bool isTimeout = BeginProcess.WaitForExit(240000);
                if (idx <= ackTimeOut)
                {
                    result.NormalMsg = $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), *#Cmd({command})\r\n";
                    result.NormalMsg += string.Join("\r\n", NormalMsg.ToArray());
                    result.ErrMsg += string.Join("\r\n", ErrMsg.ToArray());
                    result.State = TestStatus.OK;
                }
                else
                {
                    result.NormalMsg = $"*#LoopTry({idx}), *#Spend_ms({DateTime.Now.Subtract(nowTime).TotalMilliseconds.ToString("0")}), *#Cmd({command})\r\n";
                    result.NormalMsg += string.Join("\r\n", NormalMsg.ToArray());
                    result.ErrMsg += string.Join("\r\n", ErrMsg.ToArray());
                    result.State = TestStatus.NG;
                }
            } catch (Exception e) {
                result.ErrMsg = e.Message;
            }

            if (!string.IsNullOrEmpty(result.ErrMsg) && !ignoreErr)
                result.State = TestStatus.NG;
            return result;
        }

        public static DllResult CheckBeginCommandLineFinish([Description("every 10mS check 1 time, default 500*10mS")] int checkCount = 500)
        {
            int idx = 0;
            while(idx++ < checkCount)
            {
                if (ProcessExit)
                    break;
                Thread.Sleep(10);
            }
            return (idx > checkCount) ? new DllResult(TestStatus.OK, $"BeginCommandLine finish({idx})") : new DllResult($"BeginCommandLine time out({checkCount})");
        }

        private static void OnOutputDataReceived(object sender, DataReceivedEventArgs e) {
            Process processNow = sender as Process;
            Console.WriteLine($"{DateTime.Now.ToString("HH_mm_ss_fff")}-OnOutputDataReceived {processNow.HasExited}: {e.Data}");
            //if (NormalCallback != null)
            //{
            //    NormalCallback(sender, e);
            //}
            NormalMsg.Add(e.Data);
        }

        private static void OnErrorDataReceived(object sender, DataReceivedEventArgs e) {
            Process processNow = sender as Process;
            Console.WriteLine($"{DateTime.Now.ToString("HH_mm_ss_fff")}-OnErrorDataReceived {processNow.HasExited}: {e.Data}");
            //if (ErrorCallback != null)
            //{
            //    ErrorCallback(sender, e);
            //}
            ErrMsg.Add(e.Data);
        }

        private static void ProcessExited(object sender, System.EventArgs e)
        {
            Process processNow = sender as Process;
            Console.WriteLine($"{DateTime.Now.ToString("HH_mm_ss_fff")}-ProcessExited {processNow.HasExited}");
            ProcessExit = true;
        }

        [Description("don't use, prepare remove\r\n" +
           "cmd = command + space + parameter")]
        public static DllResult CommandWithParameter(
           [Description("ack message")] ref string ack,
           [Description("command")] string command,
           [Description("parameter")] string parameter,
           [Description("ignre error message")] bool ignoreErr = false,
           [Description("ignre timeout error")] bool ignoreTimeout = false,
           [Description("default 1000mS, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            ack = "";
            DllResult result = new DllResult(TestStatus.NG);
            if (command == null || command.Length == 0) {
                result.ErrMsg = "CommandParameter- commands is null";
                return result;
            }

            if (parameter == null || parameter.Length == 0) {
                result.ErrMsg = "CommandParameter- parameter is null";
                return result;
            }
            string cmd = $"{command} {parameter}";
            result = CommandLine(ref ack, cmd, ignoreErr, ignoreTimeout, ackTimeOut);
            return result;
        }

        [Description("Will delete, don't use, Loop pull file times refer tryCnt, then read file content\r\n" +
            "command example: adb pull command_ack.txt\r\n" +
            "pullCmd excute times refer tryCnt parameter")]
        public static DllResult PullFileContent(
            [Description("pull command")] string pullCmd,
            [Description("return file content by string array")] ref string[] content,
            [Description("every 100mS check file 1 time, default check 20 times")] int tryCnt = 20,
            [Description("ignre error message")] bool ignoreErr = false,
            [Description("ignre timeout error")] bool ignoreTimeout = false,
            [Description("command ack timeout, set -1 is represents an infinite time-out")] int ackTimeOut = 1000) {
            DllResult result = new DllResult();
            if (content != null && content.Length > 0) {
                Array.Clear(content, 0, content.Length);
                content = new string[0];
            }

            string fileName = Path.GetFileName(pullCmd);

            if (File.Exists(fileName))
                File.Delete(fileName);

            string ack = "";
            isStop = false;
            for (int idx = 0; idx < tryCnt; idx++) {
                if (isStop)
                    break;
                CommandLine(ref ack, pullCmd, ignoreErr, ignoreTimeout, ackTimeOut);
                if (!File.Exists(fileName)) {
                    MiscUtility.DelayMillisecond(100);
                    continue;
                }
                content = File.ReadAllLines(fileName);
                if (content != null && content.Length != 0)
                    break;
            }

            result.State = (content == null || content.Length == 0) ? TestStatus.NG : TestStatus.OK;
            if (result.State == TestStatus.OK) {
                string strTemp = String.Join(",", content);
                result.NormalMsg = $"PullFileContent:OK, File:'{fileName}', Content:{strTemp}";
            } else
                result.ErrMsg = $"PullFileContent:NG, File:'{fileName}' content is empty";

            return result;
        }
    }
}
