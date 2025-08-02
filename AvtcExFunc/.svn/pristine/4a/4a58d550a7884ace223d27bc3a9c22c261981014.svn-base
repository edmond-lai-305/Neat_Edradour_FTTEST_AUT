using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Force.Crc32;
using System.IO;
using CommonDefine;

namespace AvtcExFunc
{
    public class MiscUtility
    {
        public static List<string> ListMoveFilePath = new List<string>();
        public static DllResult TellEngineMoveFilePath(
           [Description("file Path 1")] string filePath1,
           [Description("file Path 2")] string filePath2,
           [Description("file Path 3")] string filePath3,
           [Description("file Path 4")] string filePath4,
           [Description("file Path 5")] string filePath5,
           [Description("Create new List path or not")] bool isCreateNew = false)
        {
            DllResult result = new DllResult(TestStatus.NG);
            if (isCreateNew)
                ListMoveFilePath.Clear();
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);
            ListMoveFilePath.Add(filePath);
            result.State = TestStatus.OK;
            return result;
        }

        public static DllResult TellEngineStoreResult(
           [Description("var rename")] string varRename,
           [Description("min limit")] double minLmt,
           [Description("in value")] object inValue,
           [Description("max limit")] double maxLmt)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            string strValue = StringUtility.objectGetString(inValue);

            result.CellResults.Add(new ResultValueClass(varRename, strValue, minLmt.ToString(), maxLmt.ToString()));
            result.State = TestStatus.OK;
            return result;
        }

        [AvtcMethodDefAttribute("Tell Engine Store Result", true)]
        public static DllResult TellEngineStoreKppnSn(
            [Description("list of KppnTypeSn")] List<KppnTypeSn> array,
           [Description("target kpnn type")] string targetKpnnType,
           [Description("rename target kpnn type")] string targetRename,
           [Description("find component by keywork")] bool findByKeyword = true,
           [Description("auto append count when find count > 1")] bool autoAppendCount = true
           )
        {//
            DllResult result = new DllResult(TestStatus.NG);

            Type tpe = array.GetType();
            if (tpe.IsArray)
            {
                //foreach (var each in inValuet as Array)
                //{
                //    //result.CellResults.Add(new ResultValueClass(varRename, strValue, minLmt.ToString(), maxLmt.ToString()));
                //}
            }
            else if (tpe.Name == "List`1")
            {
                int cnt = 0;
                List<KppnTypeSn> find = new List<KppnTypeSn>();
                if (findByKeyword)
                    find = array.FindAll(a => a.kppn_type.ToLower().Contains(targetKpnnType.ToLower()));
                else
                    find = array.FindAll(a => a.kppn_type == targetKpnnType);

                result.NormalMsg = $"*#KppnType({targetKpnnType})";
                if (find.Count == 1)
                {
                    if (string.IsNullOrEmpty(targetRename))
                        result.CellResults.Add(new ResultValueClass(find[0].kppn_type, find[0].kppn_sn));
                    else
                        result.CellResults.Add(new ResultValueClass(targetRename, find[0].kppn_sn));
                }
                else if (find.Count > 1)
                {
                    foreach (var each in find)
                    {
                        if (string.IsNullOrEmpty(targetRename))
                        {
                            if (autoAppendCount)
                                result.CellResults.Add(new ResultValueClass(each.kppn_type + cnt++, each.kppn_sn));
                            else
                                result.CellResults.Add(new ResultValueClass(each.kppn_type, each.kppn_sn));
                        }
                        else
                        {
                            if (autoAppendCount)
                                result.CellResults.Add(new ResultValueClass(targetRename + cnt++, each.kppn_sn));
                            else
                                result.CellResults.Add(new ResultValueClass(targetRename, each.kppn_sn));
                        }
                    }
                }
                else
                    result.NormalMsg += " not find";
            }

            result.State = TestStatus.OK;
            return result;
        }



        [Description("Save All KppnSn into summay, replace targetKpnnType title from findByKeyword: EG:LCM,TOUCH place = LCM_SN,TOUCH_SN  ")]
        public static DllResult StoreALLKppnSn(
           [Description("list of KppnTypeSn")] List<KppnTypeSn> array,
           [Description("target kpnn type")] string targetKpnnType,
           [Description("rename target kpnn type")] string targetRename,
           [Description("find component by keywork")] bool findByKeyword = true,
           [Description("auto append count when find count > 1")] bool autoAppendCount = true
           )
        {//
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                Type tpe = array.GetType();
                int cnt = 0;
                if (tpe.Name == "List`1")
                {
                    if (!string.IsNullOrEmpty(targetKpnnType))
                    {
                        //Get Define title
                        string[] arrKPSNType = targetKpnnType.Split(new char[] { ',' });
                        string[] arrtargetRename = targetRename.Split(new char[] { ',' });
                        if (arrKPSNType.Length > 1)
                        {
                            if (arrKPSNType.Length != arrtargetRename.Length)
                            {
                                result.ErrMsg = $"*#KppnType({targetKpnnType})";
                                result.State = TestStatus.NG;
                                return result;
                            }

                            List<KppnTypeSn> find = new List<KppnTypeSn>();

                            for (int i = 0; i < arrKPSNType.Length; i++)
                            {
                                find = array.FindAll(a => a.kppn_type.ToLower().Contains(arrKPSNType[i].ToLower()));
                                if (find.Count == 1)
                                {
                                    if (string.IsNullOrEmpty(arrtargetRename[i]))
                                    {
                                        result.CellResults.Add(new ResultValueClass(find[0].kppn_type, find[0].kppn_sn));
                                        result.NormalMsg += $"*#KppnType({find[0].kppn_type}： {find[0].kppn_sn}\r\n)";
                                    }
                                    else
                                    {
                                        result.CellResults.Add(new ResultValueClass(arrtargetRename[i], find[0].kppn_sn));
                                        result.NormalMsg += $"*#KppnType({arrtargetRename[i]}： {find[0].kppn_sn}\r\n)";
                                    }

                                }
                                else if (find.Count > 1)
                                {
                                    foreach (var each in find)
                                    {
                                        if (string.IsNullOrEmpty(arrtargetRename[i]))
                                        {
                                            if (autoAppendCount)
                                            {
                                                result.CellResults.Add(new ResultValueClass(each.kppn_type + cnt++, each.kppn_sn));
                                                result.NormalMsg += $"*#KppnType({each.kppn_type + cnt++}： {each.kppn_sn}\r\n)";
                                            }

                                            else
                                            {
                                                result.CellResults.Add(new ResultValueClass(each.kppn_type, each.kppn_sn));
                                                result.NormalMsg += $"*#KppnType({each.kppn_type}： {each.kppn_sn}\r\n)";
                                            }

                                        }
                                        else
                                        {
                                            if (autoAppendCount)
                                            {
                                                result.CellResults.Add(new ResultValueClass(arrtargetRename[i] + cnt++, each.kppn_sn));
                                                result.NormalMsg += $"*#KppnType({each.kppn_type + cnt++}： {each.kppn_sn}\r\n)";
                                            }
                                            else
                                            {
                                                result.CellResults.Add(new ResultValueClass(arrtargetRename[i], each.kppn_sn));
                                                result.NormalMsg += $"*#KppnType({each.kppn_type}： {each.kppn_sn}\r\n)";
                                            }

                                        }
                                    }
                                }
                            }

                        }
                    }
                    else
                    {
                        foreach (var each in array)
                        {

                            if (autoAppendCount)
                            {
                                result.CellResults.Add(new ResultValueClass(each.kppn_type + cnt++, each.kppn_sn));
                                result.NormalMsg += $"*#KppnType({each.kppn_type + cnt++}： {each.kppn_sn}\r\n)";
                            }

                            else
                            {
                                result.CellResults.Add(new ResultValueClass(each.kppn_type, each.kppn_sn));
                                result.NormalMsg += $"*#KppnType({each.kppn_type}： {each.kppn_sn}\r\n)";
                            }

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"*#StoreALLKppnSn Exp: ({ex.Message})";
                return result;
            }

           
            result.State = TestStatus.OK;
            return result;
        }

        [Description("From Array KPPN get item value, bacasue dictionary ERR ")]
        public static DllResult GetKppnSnValue(
          [Description("list of KppnTypeSn")] List<KppnTypeSn> array,
          [Description("target kpnn type")] string targetKpnnType,
          [Description("return value")] ref string returnValue
          )
        {
            // beacause jsondictionary get value err :System.ArgumentException: An item with the same key has already been added.
            // create new fucntion to get value
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                returnValue = string.Empty;
                Type tpe = array.GetType();
                if (tpe.Name == "List`1")
                {
                    int cnt = 0;
                    List<KppnTypeSn> find = new List<KppnTypeSn>();
                    find = array.FindAll(a => a.kppn_type.ToLower().Contains(targetKpnnType.ToLower()));
                    if (find.Count == 1)
                    {
                        returnValue = find[0].kppn_sn;
                        result.NormalMsg = $"*#KppnType({targetKpnnType}: {find[0].kppn_sn})";
                    }
                    else if (find.Count > 1)
                    {
                        foreach (var each in find)
                        {
                            returnValue += each.kppn_sn + "\r\n";

                        }
                        result.NormalMsg = $"*#KppnType({targetKpnnType}: {returnValue})";
                    }
                }

            }
            catch(Exception ex)
            {
                result.ErrMsg = $"*# GetKppnSnValue Exp: {ex.Message} )";
                result.State = TestStatus.NG;
                return result;
            }


            result.State = TestStatus.OK;
            return result;
        }


        [Description("Append ALL KppnSnto Txt , use to write device_info.txt")]
        public static DllResult AppendALLKppnSntoTxt(
          [Description("file Path 1")] object filePath1,
          [Description("file Path 2")] object filePath2,
          [Description("file Path 3")] object filePath3,
          [Description("file Path 4")] object filePath4,
          [Description("file Path 5")] object filePath5,
          [Description("list of KppnTypeSn")] List<KppnTypeSn> array,
          [Description("target kpnn type")] string targetKpnnType,
          [Description("rename target kpnn type")] string targetRename,
          [Description("find component by keywork")] bool findByKeyword = true,
          [Description("auto append count when find count > 1")] bool autoAppendCount = true      
          )
        {//
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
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

                    Type tpe = array.GetType();
                    if (tpe.IsArray)
                    {
                        //foreach (var each in inValuet as Array)
                        //{
                        //    //result.CellResults.Add(new ResultValueClass(varRename, strValue, minLmt.ToString(), maxLmt.ToString()));
                        //}
                    }
                    else if (tpe.Name == "List`1")
                    {
                        int cnt = 0;
                        string content = string.Empty;
                        if (!string.IsNullOrEmpty(targetKpnnType))
                        {
                            string[] arrKPSNType = targetKpnnType.Split(new char[] { ',' });
                            string[] arrtargetRename = targetRename.Split(new char[] { ',' });
                            if (arrKPSNType.Length != arrtargetRename.Length)
                            {
                                //NG
                            }

                            List<KppnTypeSn> find = new List<KppnTypeSn>();
                            if (arrKPSNType.Length > 1)
                            {
                                for (int i = 0; i < arrKPSNType.Length; i++)
                                {
                                    find = array.FindAll(a => a.kppn_type.ToLower().Contains(arrKPSNType[i].ToLower()));
                                    if (find.Count == 1)
                                    {
                                        if (string.IsNullOrEmpty(arrtargetRename[i]))
                                            content = $"{find[0].kppn_type}= {find[0].kppn_sn}\r\n";
                                        else
                                            content = $"{arrtargetRename[i]}= {find[0].kppn_sn}\r\n";
                                        File.AppendAllText(filePath, content + "\r\n", Encoding.UTF8);
                                    }
                                    else if (find.Count > 1)
                                    {
                                        foreach (var each in find)
                                        {
                                            if (string.IsNullOrEmpty(arrtargetRename[i]))
                                            {
                                                if (autoAppendCount)
                                                    content = $"{each.kppn_type}_{cnt++}= {each.kppn_sn}\r\n";

                                                else
                                                    content = $"{each.kppn_type}= {each.kppn_sn}\r\n";
                                            }
                                            else
                                            {
                                                if (autoAppendCount)
                                                    content = $"{arrtargetRename[i]}{cnt++}= {each.kppn_sn}\r\n";

                                                else
                                                    content = $"{arrtargetRename[i]}= {each.kppn_sn}\r\n";
                                            }
                                            File.AppendAllText(filePath, content + "\r\n", Encoding.UTF8);
                                        }
                                    }
                                }
                            }
                        }

                        else
                        {
                            foreach (var each in array)
                            {
                                content = $"{each.kppn_type}= {each.kppn_sn}";
                                File.AppendAllText(filePath, content + "\r\n", Encoding.UTF8);
                            }
                        }
                    }
                }
            }
            catch(Exception ex)
            {
                result.ErrMsg = $"*#AppendALLKppnSntoTxt exp: ({ex.Message})";
                result.State = TestStatus.NG;
                return result;
            }
            result.NormalMsg = $"*#KppnType({targetKpnnType})";
            result.State = TestStatus.OK;
            return result;
        }
       
        
        [Description("Delay millisecond")]
        public static DllResult DelayMillisecond(int ms = 100)
        {
            DllResult result = new DllResult();
            if (ms == 0)
            {
                result.ErrMsg = "Can't set millisecond = 0";
                result.State = TestStatus.NG;
                return result;
            }
            Thread.Sleep(ms);
            result.State = TestStatus.OK;
            return result;
        }

        [Description("MessageBox window")]
        public static DllResult MessageBoxYesNo(string title, string content)
        {
            DllResult result = new DllResult();
            DialogResult msgResult = MessageBox.Show(content, title, MessageBoxButtons.YesNo);
            result.State = msgResult == DialogResult.Yes ? TestStatus.OK : TestStatus.NG;
            return result;
        }

        [Description("Get Date Time")]
        public static DllResult GetDateTime(ref string strTime, string format = "yyyyMMdd_HHmmss")
        {
            DllResult result = new DllResult();

            try
            {
                strTime = DateTime.Now.ToString(format);
                result.State = TestStatus.OK;
            }
            catch (Exception e)
            {
            }

            return result;
        }

        //[Description("Compute Crc32 from file")]
        //public static DllResult ComputeCrc32(ref uint crc, byte[] data)
        //{
        //    DllResult result = new DllResult(TestStatus.NG);
        //    try
        //    {
        //        crc = Crc32Algorithm.Compute(data);
        //        result = new DllResult(TestStatus.OK, $"Crc={crc}");
        //    }
        //    catch (Exception ex)
        //    {
        //        crc = 0;
        //        result.ErrMsg = ex.Message;
        //    }

        //    return result;
        //}

        [Description("Compute Crc32 from file")]
        public static DllResult ComputeCrc32(ref uint crc, 
            byte[] data,
            [Description("calculate CRC start index of bytes")] int offset = 0,
            [Description("if length set -1, will set length = byte.length - offset")] int length = -1)
        {
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                if (length < 0)
                {
                    length = data.Length - offset;
                    if (length <= 0)
                    {
                        return new DllResult($"bin offset = length");
                    }
                }
                else if ((offset + length) > data.Length)
                {
                    return new DllResult($"(offset+length) > data.Length");
                }
                crc = Crc32Algorithm.Compute(data, offset, length);
                result = new DllResult(TestStatus.OK, $"Crc={crc}");
            }
            catch (Exception ex)
            {
                crc = 0;
                result.ErrMsg = ex.Message;
            }

            return result;
        }

        [Description("Compute Crc32 from file, don't use, will remove")]
        public static DllResult ComputeCrc32FromFile(
            [Description("Return uint")] ref uint crc,
            [Description("Return uint")] ref uint fileLength,
            [Description("file path1")] object filePath1,
            [Description("file path2")] object filePath2,
            [Description("file path3")] object filePath3,
            [Description("file path4")] object filePath4,
            [Description("file path5")] object filePath5
            )
        {
            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);
            DllResult result = new DllResult(TestStatus.NG);
            if (!File.Exists(filePath))
                return new DllResult($"binPath({filePath}) isn't exit");
            try
            {
                byte[] data = File.ReadAllBytes(filePath);
                fileLength = Convert.ToUInt32(data.Length);

                crc = Crc32Algorithm.Compute(data);
                result = new DllResult(TestStatus.OK, $"Crc={crc},fileLength={fileLength}");
            }
            catch (Exception ex)
            {
                crc = 0;
                result.ErrMsg = ex.Message;
            }

            return result;
        }

        [EventIgnoreFlag]
        [Description("Compute check from byte array")]
        public static int CalculateChecksum(byte[] dataBytes, int startIdx, int bytesLength)
        {
            if (dataBytes.Length < startIdx + bytesLength)
                return 0;
            int checksum = 0;
            for (int idx = startIdx; idx < dataBytes.Length && idx < startIdx + bytesLength; idx++)
            {
                checksum += dataBytes[idx];
            }
            checksum = ~checksum;
            return checksum;
        }
    }
    //public enum VariableComparison
    //{
    //    [Description("var1 == var2")]
    //    Equal,
    //    [Description("var1 != var2")]
    //    NotEqual,
    //    [Description("var1 > var2")]
    //    Over,
    //    [Description("var1 < var2")]
    //    Less,
    //    [Description("var1 <= var2")]
    //    LessEqual,
    //    [Description("var1 >= var2")]
    //    OverEqual,
    //}

    //public enum VariableOperation
    //{
    //    [Description("var1 + var2 = outVar")]
    //    Plus,
    //    [Description("var1 - var2 = outVar")]
    //    Minus,
    //    [Description("var1 * var2 = outVar")]
    //    Multiply,
    //    [Description("var1 / var2 = outVar")]
    //    Divide,
    //    [Description("var1 % var2 = outVar")]
    //    Remainder,
    //    [Description("var1 power var2 = outVar")]
    //    Power,
    //    [Description("var1 AND var2 = outVar")]
    //    And,
    //    [Description("var1 OR var2 = outVar")]
    //    Or,
    //    [Description("var1 XOR var2 = outVar")]
    //    Xor,
    //    [Description("abs(var1 + var2) = outVar")]
    //    AbsPlus,
    //    [Description("abs(var1 - var2) = outVar")]
    //    AbsMinus,
    //    [Description("abs(var1 * var2) = outVar")]
    //    AbsMultiply,
    //    [Description("abs(var1 / var2) = outVar")]
    //    AbsDivide,
    //}
}
