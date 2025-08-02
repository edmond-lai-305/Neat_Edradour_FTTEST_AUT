using CommonUtility.Extensions;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.IO.Compression;
using System.Xml.Linq;
using System.Reflection;
using System.Net.NetworkInformation;
using System.Windows.Forms;
using CommonDefine;
using Force.Crc32;
using System.Drawing;

namespace AvtcExFunc
{
    public class FileUtility
    {
        public static List<string> FileExtCanReadContent = new List<string>() { ".txt", ".log", ".csv", ".json", ".ini" };
        [Description("File Delete")]
        public static DllResult DeleteFile(
            [Description("file path1")] object filePath1,
            [Description("file path2")] object filePath2,
            [Description("file path3")] object filePath3,
            [Description("file path4")] object filePath4,
            [Description("file path5")] object filePath5)
        {
            DllResult result = new DllResult();
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);
            if (string.IsNullOrEmpty(filePath))
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"filePath is empty";
            }
            else
            {
                File.Delete(filePath);
                result.State = TestStatus.OK;
                result.NormalMsg = $"Delete Success: '{filePath}'";
            }

            return result;
        }

        [Description("Loop pull file times refer tryCnt\r\n" +
            "actual command: pullCmd fileSavePath\r\n" +
            "pullCmd example: adb pull command_ack.txt\r\n" +
            "fileSavePath example: wifi.txt")]
        public static DllResult ReadFile(
            [Description("return file content by string")] ref object content,
            [Description("file path1")] object filePath1,
            [Description("file path2")] object filePath2,
            [Description("file path3")] object filePath3,
            [Description("file path4")] object filePath4,
            [Description("file path5")] object filePath5,
            [Description("delete file before read")] bool isPreDelete = false,
            [Description("every 100mS check file 1 time, default check 20 times")] int fileTryCnt = 20)
        {
            DllResult result = new DllResult();
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);
            if (string.IsNullOrEmpty(filePath))
                return new DllResult($"parameter filePath is empty");
            if (isPreDelete && File.Exists(filePath))
                File.Delete(filePath);

            Type tpeContent = content.GetType();
            if (!(tpeContent.Name.Contains("String") || tpeContent.Name.Equals("Object")))
                return new DllResult($"content isn't string or object type");

            string ext = Path.GetExtension(filePath);
            int findIdx = FileExtCanReadContent.FindIndex(a => a == ext);
            int idx = 0;

            for (; idx < fileTryCnt; idx++)
            {
                if (!File.Exists(filePath))
                {
                    MiscUtility.DelayMillisecond(100);
                    continue;
                }
                try
                {
                    if (findIdx >= 0)
                    {// need read file
                        if (tpeContent.IsArray || tpeContent.Name.Equals("Object"))
                        {
                            content = File.ReadAllLines(filePath);
                            if (content != null && ((string[])content).Length != 0)
                            {
                                return new DllResult(TestStatus.OK, $"read file '{filePath}'");
                            }
                        }
                        else
                        {
                            content = File.ReadAllText(filePath);
                            if (content != null && ((string)content).Length != 0)
                            {
                                return new DllResult(TestStatus.OK, $"read file '{filePath}'");
                            }
                        }
                    }
                    else
                    {
                        return new DllResult(TestStatus.OK, $"not support read this file '{filePath}'");
                    }
                }
                catch(Exception ex)
                {
                    Console.WriteLine($"ReadFile: {ex.ToString()}");
                    MiscUtility.DelayMillisecond(100);
                }
            }

            if (idx == fileTryCnt)
            {
                if (findIdx >= 0)
                    result = new DllResult($"read file '{filePath}'");
                else
                    result = new DllResult($"file '{filePath}'");
            }

            return result;
        }

        public static DllResult ListFile(string dirPath, ref List<string> lstFiles)
        {
            DllResult rtn = new DllResult(TestStatus.NG);
            try
            {
                foreach (string d in Directory.GetDirectories(dirPath))
                {
                    ListFile(d, ref lstFiles);
                }
                foreach (var file in Directory.GetFiles(dirPath))
                {
                    //This is where you would manipulate each file found, e.g.:
                    lstFiles.Add(file);
                }
            }
            catch (System.Exception e)
            {
                MessageBox.Show(e.Message);
            }
            rtn.State = TestStatus.OK;
            return rtn;
        }

        //rdkmodify
        public static DllResult MoveFiles(
            object sourcePath1,
            object sourcePath2,
            object sourcePath3,
            object sourcePath4,
            object sourcePath5,
            object destPath1,
            object destPath2,
            object destPath3,
            object destPath4,
            object destPath5,
            object prefixFileName1,
            object prefixFileName2,
            object prefixFileName3,
            object prefixFileName4,
            object prefixFileName5)
        {
            DllResult result = new DllResult(TestStatus.NG);
            string sourcePath = StringUtility.objectGetString(sourcePath1);
            sourcePath += StringUtility.objectGetString(sourcePath2);
            sourcePath += StringUtility.objectGetString(sourcePath3);
            sourcePath += StringUtility.objectGetString(sourcePath4);
            sourcePath += StringUtility.objectGetString(sourcePath5);

            string destPath = StringUtility.objectGetString(destPath1);
            destPath += StringUtility.objectGetString(destPath2);
            destPath += StringUtility.objectGetString(destPath3);
            destPath += StringUtility.objectGetString(destPath4);
            destPath += StringUtility.objectGetString(destPath5);

            string finalName = StringUtility.objectGetString(prefixFileName1);
            finalName += StringUtility.objectGetString(prefixFileName2);
            finalName += StringUtility.objectGetString(prefixFileName3);
            finalName += StringUtility.objectGetString(prefixFileName4);
            finalName += StringUtility.objectGetString(prefixFileName5);

            Directory.CreateDirectory(destPath);
            FileInfo fileInfo = new FileInfo(sourcePath);
            if ((int)fileInfo.Attributes == -1)
                return new DllResult($"'{sourcePath}' folder isn't exist");

            if (fileInfo.Attributes == FileAttributes.Directory)
            {
                List<string> lstFiles = new List<string>();
                FileUtility.ListFile(fileInfo.FullName, ref lstFiles);
                foreach (string each in lstFiles)
                {
                    FileInfo fileInfo2 = new FileInfo(each);
                    string temp = destPath + finalName + fileInfo2.Name;
                    if (File.Exists(temp))
                        File.Delete(temp);
                    File.Move(each, temp);
                }
            }
            else if (fileInfo.Attributes == FileAttributes.Archive)
            {
                finalName += fileInfo.Name;
                if (File.Exists(destPath + finalName))
                    File.Delete(destPath + finalName);
                File.Move(sourcePath, destPath + finalName);
            }

            result.State = TestStatus.OK;
            return result;
        }

        [EventIgnoreFlag]
        [DllImport("kernel32", EntryPoint = "GetPrivateProfileStringA", CharSet = CharSet.Ansi, SetLastError = true, ExactSpelling = true)]
        public static extern int GetPrivateProfileString(string lpApplicationName, string lpKeyName, string lpDefault, StringBuilder lpReturnedString, int nSize, string lpFileName);
        
        [EventIgnoreFlag]
        [DllImport("kernel32", EntryPoint = "WritePrivateProfileStringA", CharSet = CharSet.Ansi, SetLastError = true, ExactSpelling = true)]
        public static extern bool WritePrivateProfileString(String lpApplicationName, String lpKeyName, String lpString, String lpFileName);
        
        [EventIgnoreFlag]
        [DllImport("kernel32", EntryPoint = "GetPrivateProfileSectionNames", CharSet = CharSet.Ansi, SetLastError = true, ExactSpelling = true)]
        public static extern bool GetPrivateProfileSectionNames(StringBuilder lpReturnedString, int nSize, string lpFileName);


        [Description("Read ini file\r\n" +
            "filePath = filePath1 + 2 +3 + 4 + 5")]
        public static DllResult ReadIniFile(
            [Description("file Path 1")] object filePath1,
            [Description("file Path 2")] object filePath2,
            [Description("file Path 3")] object filePath3,
            [Description("file Path 4")] object filePath4,
            [Description("file Path 5")] object filePath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("read content")] ref string content)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"'{filePath}' isn't exist";
                return result;
            }
            try
            {
                StringBuilder strRead = new StringBuilder(1024);
                content = null;
                int str_length = 0;

                strRead.Length = 0;
                str_length = GetPrivateProfileString(section, key, "", strRead, 1024, filePath);
                if (strRead.Length != 0)
                {
                    content = strRead.ToString();
                    result.State = TestStatus.OK;
                    result.NormalMsg = $"'{filePath}', *#Read {key}={content}";
                }
                else
                {
                    result.ErrMsg = $"file({filePath}) key({key}) is empty";
                }
            }
            catch (Exception ex)
            {
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [Description("Write ini file\r\n" +
            "filePath = filePath1 + 2 +3 + 4 + 5\r\n" +
            "write content = content1 + 2 + 3")]
        public static DllResult WriteIniFile(
            [Description("file Path 1")]object filePath1,
            [Description("file Path 2")]object filePath2,
            [Description("file Path 3")]object filePath3,
            [Description("file Path 4")]object filePath4,
            [Description("file Path 5")]object filePath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("write content")] object content1,
            [Description("write content")] object content2,
            [Description("write content")] object content3)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            string content = StringUtility.objectGetString(content1);
            content += StringUtility.objectGetString(content2);
            content += StringUtility.objectGetString(content3);
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return new DllResult($"'{filePath}' isn't exist");
            }
            try
            {
                bool isOk = WritePrivateProfileString(section, key, content, filePath);
                if (isOk)
                {
                    result = new DllResult(TestStatus.OK, $"write key({content})");
                    result.State = TestStatus.OK;
                }
            }
            catch (Exception ex)
            {
                result.ErrMsg = $"WriteIniFile exception-{ex.Message}";
            }

            return result;
        }

        [Description("Append All content to file")]
        public static DllResult AppendAllText(
            ref string content,
            [Description("file Path 1")] object filePath1,
            [Description("file Path 2")] object filePath2,
            [Description("file Path 3")] object filePath3,
            [Description("file Path 4")] object filePath4,
            [Description("file Path 5")] object filePath5,
            [Description("time format, if empty will not insert time")] string timeFormat = ""
            )
        {
            DllResult result = new DllResult();
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (string.IsNullOrEmpty(filePath))
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"\"{filePath}\" isn't exist";
            }
            else
            {
                if (!string.IsNullOrEmpty(timeFormat))
                {
                    string strTime = DateTime.Now.ToString(timeFormat);
                    content = strTime + ", " + content;
                }
                    
                File.AppendAllText(filePath, content + "\r\n", Encoding.UTF8);
                result.State = TestStatus.OK;
                result.NormalMsg = $"AppendAllText : '{filePath}'";
            }
            return result;
        }

        [Description("Zip file")]
        public static DllResult AddFile2Zip(
            [Description("file path")] object sourceFilePath1,
            [Description("file path")] object sourceFilePath2,
            [Description("file path")] object sourceFilePath3,
            [Description("file path")] object sourceFilePath4,
            [Description("file path")] object sourceFilePath5,
            [Description("zip path")] object zipPath1,
            [Description("zip path")] object zipPath2,
            [Description("zip path")] object zipPath3,
            [Description("zip path")] object zipPath4,
            [Description("zip path")] object zipPath5)
        {
            DllResult result;

            string sourceFilePath = StringUtility.objectGetString(sourceFilePath1);
            sourceFilePath += StringUtility.objectGetString(sourceFilePath2);
            sourceFilePath += StringUtility.objectGetString(sourceFilePath3);
            sourceFilePath += StringUtility.objectGetString(sourceFilePath4);
            sourceFilePath += StringUtility.objectGetString(sourceFilePath5);

            string zipPath = StringUtility.objectGetString(zipPath1);
            zipPath += StringUtility.objectGetString(zipPath2);
            zipPath += StringUtility.objectGetString(zipPath3);
            zipPath += StringUtility.objectGetString(zipPath4);
            zipPath += StringUtility.objectGetString(zipPath5);

            if (string.IsNullOrEmpty(sourceFilePath))
                return new DllResult("'filePath' is null");
            if (string.IsNullOrEmpty(zipPath))
                return new DllResult("'zipPath' is null");

            ZipArchive archive = null;
            try
            {
                FileInfo fileInfo = new FileInfo(sourceFilePath);
                if ((int)fileInfo.Attributes == -1)
                    return new DllResult($"'{sourceFilePath}' folder isn't exist");

                ZipArchiveMode zipMode = ZipArchiveMode.Create;
                if (File.Exists(zipPath))
                    zipMode = ZipArchiveMode.Update;
                archive = ZipFile.Open(zipPath, zipMode);

                if (fileInfo.Attributes == FileAttributes.Directory)
                    archive.ZipDirectory(fileInfo.FullName, zipMode);
                else if (fileInfo.Attributes == FileAttributes.Archive)
                    archive.ZipFile(fileInfo, fileInfo.DirectoryName, zipMode);

                result = new DllResult(TestStatus.OK, $"'{sourceFilePath}' Zip to '{zipPath}'");
            }
            catch (Exception ex)
            {
                result = new DllResult($"FileZip exception-{ex.Message}");
            }
            if (archive != null)
            {
                archive.Dispose();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            return result;
        }

        [Description("Create Folder")]
        public static DllResult CreateFolder(
            [Description("folder path1")] object folderPath1,
            [Description("folder path2")] object folderPath2,
            [Description("folder path3")] object folderPath3,
            [Description("folder path4")] object folderPath4,
            [Description("folder path5")] object folderPath5)
        {
            string folderPath = StringUtility.objectGetString(folderPath1);
            folderPath += StringUtility.objectGetString(folderPath2);
            folderPath += StringUtility.objectGetString(folderPath3);
            folderPath += StringUtility.objectGetString(folderPath4);
            folderPath += StringUtility.objectGetString(folderPath5);
            Directory.CreateDirectory(folderPath);
            return new DllResult(TestStatus.OK, $"Create folder({folderPath})");
        }

        [Description("Value to Binary file")]
        public static DllResult Value2Bin(
            [Description("value 1")] object value1,
            [Description("value 2")] object value2,
            [Description("value 3")] object value3,
            [Description("value 4")] object value4,
            [Description("value 5")] object value5,
            [Description("create new binary file")] bool isCreateNew,
            [Description("bin Path 1")] string binPath1,
            [Description("bin Path 2")] string binPath2,
            [Description("bin Path 3")] string binPath3,
            [Description("bin Path 4")] string binPath4,
            [Description("bin Path 5")] string binPath5)
        {//
            DllResult result = new DllResult(TestStatus.NG);

            string binPath = StringUtility.objectGetString(binPath1);
            binPath += StringUtility.objectGetString(binPath2);
            binPath += StringUtility.objectGetString(binPath3);
            binPath += StringUtility.objectGetString(binPath4);
            binPath += StringUtility.objectGetString(binPath5);
            try
            {
                List<byte> lstByte = new List<byte>();
                lstByte.AddRange(Encoding.UTF8.GetBytes(value1.ToString()));

                if (lstByte.Count > 0)
                {
                    if (File.Exists(binPath))
                    {
                        if (isCreateNew)
                            File.Delete(binPath);
                        else
                        {
                            byte[] readBin = File.ReadAllBytes(binPath);
                            lstByte.InsertRange(0, readBin);
                        }
                    }
                    File.WriteAllBytes(binPath, lstByte.ToArray());
                    result = new DllResult(TestStatus.OK, $"save bin({binPath})");
                }
                else
                    return new DllResult($"file({binPath}) lstByte count is 0");
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }


        //add by thai 20240816 for merge 2 file bin
        [Description("Merge 2 binfile to one Binfile")]
        public static DllResult AddBin2Bin(
         [Description("bin Path 1")] string SavebinPath1,
         [Description("bin Path 2")] string SavebinPath2,
         [Description("bin Path 3")] string SavebinPath3,
         [Description("bin Path 4")] string SavebinPath4,
         [Description("bin Path 5")] string SavebinPath5,
         [Description("create new binary file")] bool isCreateNew,
         [Description("bin Path 1")] string binPath1,
         [Description("bin Path 2")] string binPath2,
         [Description("bin Path 3")] string binPath3,
         [Description("bin Path 4")] string binPath4,
         [Description("bin Path 5")] string binPath5)
        {
            DllResult result = new DllResult(TestStatus.NG);
            string SavebinPath = StringUtility.objectGetString(SavebinPath1);
            SavebinPath += StringUtility.objectGetString(SavebinPath2);
            SavebinPath += StringUtility.objectGetString(SavebinPath3);
            SavebinPath += StringUtility.objectGetString(SavebinPath4);
            SavebinPath += StringUtility.objectGetString(SavebinPath5);
            string binPath = StringUtility.objectGetString(binPath1);
            binPath += StringUtility.objectGetString(binPath2);
            binPath += StringUtility.objectGetString(binPath3);
            binPath += StringUtility.objectGetString(binPath4);
            binPath += StringUtility.objectGetString(binPath5);
            try
            {
                List<byte> lstByte = new List<byte>();
                if (File.Exists(SavebinPath))
                {
                    if (isCreateNew)
                        File.Delete(SavebinPath);
                    else
                    {
                        byte[] readBin = File.ReadAllBytes(SavebinPath);
                        lstByte.InsertRange(0, readBin);
                    }
                }
                if (File.Exists(binPath))
                {
                    
                    byte[] readBin = File.ReadAllBytes(binPath);
                    lstByte.InsertRange(0, readBin);
                    
                }
                File.WriteAllBytes(SavebinPath, lstByte.ToArray());             
                result = new DllResult(TestStatus.OK, $"save bin({SavebinPath})");
             
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"AddBin2Bin exception-{ex.Message}";
            }

            return result;
        }


        //add 
        [Description("OpenFile Dialog return List<string> ")]
        public static DllResult OpenFileDialog2List(
            [Description("Output FileName List<string>")] ref  List<string> ArrVar
            )
        {
            OpenFileDialog openFileDialog1 = new OpenFileDialog();
            openFileDialog1.Multiselect = true;
            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                ArrVar.Clear();
                ArrVar = openFileDialog1.FileNames.ToList<string>();

            }
            return new DllResult(TestStatus.OK, $"Create folder({ArrVar})");
        }

        [Description("Get File Length")]
        public static DllResult GetFileLength(ref string strLength, string filePath = "")
        {
            DllResult result = new DllResult(TestStatus.NG);
            FileInfo fileInfo = new FileInfo(filePath);
            try
            {
                strLength = fileInfo.Length.ToString();
                result = new DllResult(TestStatus.OK, $"length={strLength}");
            }
            catch (Exception ex)
            {
            }

            return result;
        }

        [Description("Read bin file then calculate checksum")]
        public static DllResult CalculateChecksumFromFile(
         [Description("check sum")] ref int checksum,
         [Description("bin Path 1")] string binPath1,
         [Description("bin Path 2")] string binPath2,
         [Description("bin Path 3")] string binPath3,
         [Description("bin Path 4")] string binPath4,
         [Description("bin Path 5")] string binPath5,
         [Description("offset")] int offset = 0,
         [Description("if length set -1, will set length = byte.length - offset")] int length = -1)
        {
            DllResult result = new DllResult(TestStatus.NG);
            string binPath = StringUtility.objectGetString(binPath1);
            binPath += StringUtility.objectGetString(binPath2);
            binPath += StringUtility.objectGetString(binPath3);
            binPath += StringUtility.objectGetString(binPath4);
            binPath += StringUtility.objectGetString(binPath5);
            try
            {
                if (!File.Exists(binPath))
                    return new DllResult($"*#binPath({binPath}) isn't exist");
                byte[] readBin = File.ReadAllBytes(binPath);
                if (length < 0)
                {
                    length = readBin.Length - offset;
                    if (length <= 0)
                    {
                        return new DllResult($"bin offset = length");
                    }
                }
                else if ((offset + length) > readBin.Length)
                {
                    return new DllResult($"(offset+length) > data.Length");
                }

                checksum = MiscUtility.CalculateChecksum(readBin, offset, length);
                result = new DllResult(TestStatus.OK, $"checksum({checksum})");
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"CalculateChecksumFromFile exception-{ex.Message}";
            }

            return result;
        }

        [Description("Compute Crc32 from file")]
        public static DllResult CalculateCrc32FromFile(
            [Description("Return uint")] ref uint crc,
            [Description("Return uint")] ref int fileLength,
            [Description("file path1")] object filePath1,
            [Description("file path2")] object filePath2,
            [Description("file path3")] object filePath3,
            [Description("file path4")] object filePath4,
            [Description("file path5")] object filePath5,
            [Description("calculate CRC start index of bytes")] int offset = 0,
            [Description("if length set -1, will set length = byte.length - offset")] int length = -1)
        {
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);
            DllResult result = new DllResult(TestStatus.NG);
            if (!File.Exists(filePath))
                new DllResult($"binPath({filePath}) isn't exit");
            try
            {
                byte[] data = File.ReadAllBytes(filePath);
                fileLength = data.Length;
                if (length < 0)
                {
                    length = data.Length - offset;
                    if (length <= 0)
                    {
                        return new DllResult($"bin offset = length");
                    }
                }
                else if ((offset+length) > data.Length)
                {
                    return new DllResult($"(offset+length) > data.Length");
                }

                crc = Crc32Algorithm.Compute(data, offset, length);
                result = new DllResult(TestStatus.OK, $"Crc={crc},fileLength={fileLength}");
            }
            catch (Exception ex)
            {
                crc = 0;
                result.ErrMsg = ex.Message;
            }

            return result;
        }
    }
    

    public enum FileReadType 
    {
        [Description("Send Command")]
        ReadIni,
        ReadAllText,
        ReadAllLines
    }
}
