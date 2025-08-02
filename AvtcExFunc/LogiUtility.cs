using CommonUtility;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics.Eventing.Reader;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web;
using static System.Net.WebRequestMethods;
using File = System.IO.File;
using CommonDefine;
using System.Net.NetworkInformation;
using System.Diagnostics;
using System.Security.Policy;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TaskbarClock;
using Newtonsoft.Json.Linq;

namespace AvtcExFunc
{
    public class LogiUtility
    {
        public static bool isUpgradeCsv = false;
        public static List<string> ListMoveFilePath = new List<string>();
        public static DllResult AddMoveFilePath(
           [Description("file Path 1")] string filePath1,
           [Description("file Path 2")] string filePath2,
           [Description("file Path 3")] string filePath3,
           [Description("file Path 4")] string filePath4,
           [Description("file Path 5")] string filePath5,
           [Description("Create new List path or not")] bool isCreateNew = false)
        {//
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

        [Description("zip path = zipPath1+2+3\r\n" +
                     "bin path = binPath1+2+3\r\n")]
        public static DllResult SnZip2Bin(
           [Description("serial number")] string serialNumber,
           [Description("serial number length")] int snLength,
           [Description("zip path1")] object zipPath1,
           [Description("zip path2")] object zipPath2,
           [Description("zip path3")] object zipPath3,
           [Description("bin Path1")] object binPath1,
           [Description("bin Path2")] object binPath2,
           [Description("bin Path3")] object binPath3
            )
        {
            DllResult result = new DllResult(TestStatus.NG);
            string zipPath = StringUtility.objectGetString(zipPath1);
            zipPath += StringUtility.objectGetString(zipPath2);
            zipPath += StringUtility.objectGetString(zipPath3);

            string binPath = StringUtility.objectGetString(binPath1);
            binPath += StringUtility.objectGetString(binPath2);
            binPath += StringUtility.objectGetString(binPath3);

            if (!File.Exists(zipPath))
                return new DllResult($"zip '{zipPath}' isn't exist");

            List<byte> snBytes = new List<byte>();
            snBytes.AddRange(Encoding.ASCII.GetBytes(serialNumber));//rdkcheck null

            if (snBytes.Count > snLength)
                return new DllResult($"serialNumber length({snBytes.Count}) > snLength({snLength})");
            else if (snBytes.Count < snLength)
                snBytes.AddRange(new byte[snLength- snBytes.Count]);
            try
            {
                byte[] zipBytes = File.ReadAllBytes(zipPath);
                uint crc = 0;
                MiscUtility.ComputeCrc32(ref crc, zipBytes, 0, -1);

                List<byte> flashBytes = new List<byte>();
                byte[] sizeBytes = BitConverter.GetBytes(zipBytes.Length);
                byte[] crcBytes = BitConverter.GetBytes(crc);

                flashBytes.AddRange(snBytes);
                flashBytes.AddRange(sizeBytes);
                flashBytes.AddRange(crcBytes);
                flashBytes.AddRange(zipBytes);

                File.WriteAllBytes(binPath, flashBytes.ToArray());
                result.State = TestStatus.OK;
                result.NormalMsg = $"Sn({serialNumber}) + zip({zipPath}) to bin({binPath})";
            }
            catch(Exception ex)
            {
                result.ErrMsg = ex.Message;
            }

            return result;
        }
        public static DllResult ReadIniFileToBin2(
            [Description("compare step1")] string afStep1,
            [Description("compare step2")] string afStep2,
            [Description("file Path 1")] string filePath1,
            [Description("file Path 2")] string filePath2,
            [Description("file Path 3")] string filePath3,
            [Description("file Path 4")] string filePath4,
            [Description("file Path 5")] string filePath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("bin Path 1")] string binPath1,
            [Description("bin Path 2")] string binPath2,
            [Description("bin Path 3")] string binPath3,
            [Description("bin Path 4")] string binPath4,
            [Description("bin Path 5")] string binPath5)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            string filePath = filePath1 + filePath2 + filePath3 + filePath4 + filePath5;
            string binPath = binPath1 + binPath2 + binPath3 + binPath4 + binPath5;
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return new DllResult($"'{filePath}' isn't exist");
            }

            if (string.IsNullOrEmpty(afStep1))
                return new DllResult($"afStep1({afStep1}) is empty");

            if (string.IsNullOrEmpty(afStep2))
                return new DllResult($"afStep2({afStep2}) is empty");
            if (afStep1 != afStep2)
                return new DllResult(TestStatus.OK, $"ignore write to bin");
            try
            {
                string dicJson = "";
                FileUtility.ReadIniFile(filePath1, filePath2, filePath3, filePath4, filePath5, section, key, ref dicJson);
                if (string.IsNullOrEmpty(dicJson))
                    return new DllResult($"file({filePath}) key({key}) is empty");
                Dictionary<string, double> dictObj = new Dictionary<string, double>();
                JsonFile.JsonToObject<Dictionary<string, double>>(dicJson, out dictObj);
                List<byte> lstByte = new List<byte>();
                foreach (var each in dictObj)
                {
                    int dbData = Convert.ToInt16(each.Value * 1000);
                    byte upper = (byte)(dbData >> 8);
                    byte lower = (byte)(dbData & 0xff);
                    lstByte.Add(upper);
                    lstByte.Add(lower);
                }
                if (lstByte.Count > 0)
                {
                    if (File.Exists(binPath))
                    {
                        byte[] readBin = File.ReadAllBytes(binPath);
                        lstByte.InsertRange(0, readBin);
                    }
                    File.WriteAllBytes(binPath, lstByte.ToArray());
                    result = new DllResult(TestStatus.OK, $"save bin({binPath})");
                }
                else
                    return new DllResult($"file({filePath}) lstByte count is 0");
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        public static DllResult ReadIniFileToBin(
            [Description("file Path 1")] string filePath1,
            [Description("file Path 2")] string filePath2,
            [Description("file Path 3")] string filePath3,
            [Description("file Path 4")] string filePath4,
            [Description("file Path 5")] string filePath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("bin Path 1")] string binPath1,
            [Description("bin Path 2")] string binPath2,
            [Description("bin Path 3")] string binPath3,
            [Description("bin Path 4")] string binPath4,
            [Description("bin Path 5")] string binPath5)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            string filePath = filePath1 + filePath2 + filePath3 + filePath4 + filePath5;
            string binPath = binPath1 + binPath2 + binPath3 + binPath4 + binPath5;
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return new DllResult($"'{filePath}' isn't exist");
            }
            try
            {
                string dicJson = "";
                FileUtility.ReadIniFile(filePath1, filePath2, filePath3, filePath4, filePath5, section, key, ref dicJson);
                if (string.IsNullOrEmpty(dicJson))
                    return new DllResult($"file({filePath}) key({key}) is empty");
                Dictionary<string, double> dictObj = new Dictionary<string, double>();
                JsonFile.JsonToObject<Dictionary<string, double>>(dicJson, out dictObj);
                List<byte> lstByte = new List<byte>();
                foreach (var each in dictObj)
                {
                    int dbData = Convert.ToInt16(each.Value * 1000);
                    byte upper = (byte)(dbData >> 8);
                    byte lower = (byte)(dbData & 0xff);
                    lstByte.Add(upper);
                    lstByte.Add(lower);
                }
                if (lstByte.Count > 0)
                {
                    if (File.Exists(binPath))
                    {
                        byte[] readBin = File.ReadAllBytes(binPath);
                        lstByte.InsertRange(0, readBin);
                    }    
                    File.WriteAllBytes(binPath, lstByte.ToArray());
                    result = new DllResult(TestStatus.OK, $"save bin({binPath})");
                }
                else
                    return new DllResult($"file({filePath}) lstByte count is 0");
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [AvtcMethodDefAttribute("Mtf Result Check", true)]
        public static DllResult MtfResultCheck(
            [Description("output ini Path 1")] object iniPath1,
            [Description("output ini Path 2")] object iniPath2,
            [Description("output ini Path 3")] object iniPath3,
            [Description("output ini Path 4")] object iniPath4,
            [Description("output ini Path 5")] object iniPath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("Spec")] string criteria)
        {// 
            DllResult result = new DllResult(TestStatus.NG);
            Dictionary<string, double> dictValue = new Dictionary<string, double>();
            try
            {
                string dicJson = "";
                result = FileUtility.ReadIniFile(iniPath1, iniPath2, iniPath3, iniPath4, iniPath5, section, key, ref dicJson);
                if (result.State != TestStatus.OK)
                    return result;

                if (string.IsNullOrEmpty(criteria))
                    return new DllResult("spec not setting");

                JsonFile.JsonToObject<Dictionary<string, double>>(dicJson, out dictValue);

                if (dictValue == null || dictValue.Count == 0)
                    return new DllResult("dictValue.Count = 0");

                List<MtfSpecStruct> lstSpec = new List<MtfSpecStruct>();
                JsonFile.JsonToObject<List<MtfSpecStruct>>(criteria, out lstSpec);
                if (lstSpec == null || lstSpec.Count == 0)
                    return new DllResult("lstSpec.Count = 0");

                for (int idx = 0; idx < dictValue.Count; idx++)
                {
                    KeyValuePair<string, double> dictAt = dictValue.ElementAt(idx);
                    int findIdx = lstSpec.FindIndex(a => a.Key == dictAt.Key);
                    if (findIdx >= 0)
                    {
                        ResultValueClass tempResult = new ResultValueClass(dictAt.Key, dictAt.Value, lstSpec[findIdx].minValue, lstSpec[findIdx].maxValue);
                        result.CellResults.Add(tempResult);
                    }
                    else
                        result.NormalMsg += $"*#Ignore({dictAt.Key})";
                }
                result.State = result.CellResults.All(a => a.OkNg == TestStatus.OK) ? (TestStatus.OK) : TestStatus.NG;
                if (result.State == TestStatus.OK)
                    result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
                else
                    result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);

            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [AvtcMethodDefAttribute("4CR Lab use, new method", true)]
        public static DllResult LabResultCheck(
            [Description("output ini Path 1")] object iniPath1,
            [Description("output ini Path 2")] object iniPath2,
            [Description("output ini Path 3")] object iniPath3,
            [Description("output ini Path 4")] object iniPath4,
            [Description("output ini Path 5")] object iniPath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("Spec")] string criteria)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            if (string.IsNullOrEmpty(criteria))
                return new DllResult("spec is empty");

            string labResult = "";
            result = FileUtility.ReadIniFile(iniPath1, iniPath2, iniPath3, iniPath4, iniPath5, section, key, ref labResult);
            if (result.State != TestStatus.OK)
                return result;

            //labResult = "{\"01Blue\": [-1, -1, -1], \"02Green\": [0.53, 0.21, -0.58], \"03Red\": [0.14, 0.04, -0.09], \"04Yellow\": [1.01, 0.26, -0.71], \"05Magenta\": [0.75, 0.21, -0.57], \"06Cyan\": [0.82, 0.27, -0.59], \"07White\": [0.55, 0.06, -0.16], \"08Neutral8\": [0.51, 0.15, -0.4], \"09Neutral6d5\": [0.19, 0.0, 0.0], \"10Neutral5\": [1.04, 0.28, -0.72], \"11Neutral3d5\": [0.19, 0.0, -0.0], \"12Black\": [0.84, 0.23, -0.57]}";
            //criteria = "{\"1\":[ 0, 30,  30,  45, -65, -40],\"2\":[25, 55, -45, -30,  25,  45],\"3\":[20, 50,  30,  45,  15,  35],\"4\":[60, 90, -20,  -5,  50,  80],\"5\":[25, 55,  50,  35, -30,  -5],\"6\":[20, 50, -10,   5, -35, -15],\"7\":[70,100, -10,  10, -10,  10],\"8\":[60, 90, -10,  10, -10,  10],\"9\":[40, 70, -10,  10, -10,  10],\"10\":[20, 50, -10,  10, -10,  10],\"11\":[10, 40, -10,  10, -10,  10],\"12\":[ 0, 30, -15,  15, -15,  15]}";
            Dictionary<string, double[]> dictResult = new Dictionary<string, double[]>();
            JsonFile.JsonToObject<Dictionary<string, double[]>>(labResult, out dictResult);

            Dictionary<string, double[]> dictCriteria = new Dictionary<string, double[]>();
            JsonFile.JsonToObject<Dictionary<string, double[]>>(criteria, out dictCriteria);

            if (dictResult.Count != dictCriteria.Count || dictResult.Count == 0)
                return new DllResult($"result({dictResult.Count}) and Criteria({dictCriteria.Count}) count different, check setting");

            if (dictResult.ElementAt(0).Value.Length != 3) //check double[] length == 3
                return new DllResult($"result value length ({dictResult.ElementAt(0).Value.Length}) != 3");

            if (dictCriteria.ElementAt(0).Value.Length != 6) //check double[] length == 6
                return new DllResult($"Criteria value length ({dictCriteria.ElementAt(0).Value.Length}) != 6");
            result.NormalMsg = "";

            for (int idx = 0; idx < dictResult.Count; idx++)
            {
                double[] dbResult = dictResult.ElementAt(idx).Value as double[];
                double[] dbcriteria = dictCriteria.ElementAt(idx).Value as double[];

                result.CellResults.Add(new ResultValueClass(dictResult.ElementAt(idx).Key + "-l", dbResult[0], dbcriteria[0], dbcriteria[1]));
                result.CellResults.Add(new ResultValueClass(dictResult.ElementAt(idx).Key + "-a", dbResult[1], dbcriteria[2], dbcriteria[3]));
                result.CellResults.Add(new ResultValueClass(dictResult.ElementAt(idx).Key + "-b", dbResult[2], dbcriteria[4], dbcriteria[5]));
            }
            result.State = result.CellResults.All(a => a.OkNg == TestStatus.OK) ? (TestStatus.OK) : TestStatus.NG;
            if (result.State == TestStatus.OK)
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            else
                result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);
            return result;
        }

        [Description("4CR mft use, will delete, don't use")]
        public static DllResult ReadIniFileToDictionary(
            [Description("file Path 1")] object filePath1,
            [Description("file Path 2")] object filePath2,
            [Description("file Path 3")] object filePath3,
            [Description("file Path 4")] object filePath4,
            [Description("file Path 5")] object filePath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("Dictionary")] ref Dictionary<string, double> dictValue)
        {// 
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                string dicJson = "";
                result = FileUtility.ReadIniFile(filePath1, filePath2, filePath3, filePath4, filePath5, section, key, ref dicJson);
                if (result.State != TestStatus.OK)
                    return result;

                dictValue = new Dictionary<string, double>();
                JsonFile.JsonToObject<Dictionary<string, double>>(dicJson, out dictValue);

                if (dictValue == null || dictValue.Count == 0)
                    result.ErrMsg = "dictValue.Count = 0";
                else
                {
                    result = new DllResult(TestStatus.OK, $"read ini({dicJson})");
                }
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [Description("4CR mft use, will delete, don't use")]
        public static DllResult DictionaryCompareMinMax(
            [Description("key at ini")] string key,
            [Description("Dictionary")] ref Dictionary<string, double> dictValue,
            double minValue = 0,
            double maxValue = 0)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                if (dictValue.TryGetValue(key, out double dbValue))
                {
                    result = VariableUtility.VarMinMaxCompare(minValue, dbValue, maxValue);
                }
                else
                {
                    result.ErrMsg = $"key({key}) not find";
                }
                if (string.IsNullOrEmpty(result.ErrMsg))
                {
                    result.State = TestStatus.OK;
                }
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [Description("don't use")]
        public static DllResult JsonArrayDictionaryCompareMinMax(
            [Description("json string")] string jsonString,
            [Description("Dictionary")] ref Dictionary<string, double> dictValue,
            double minValue = 0,
            double maxValue = 0)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            try
            {
                string[] arrString;
                JsonFile.JsonToObject<string[]>(jsonString, out arrString);
                if (arrString == null || arrString.Length == 0)
                    return new DllResult(TestStatus.NG, "JsonArrayDictionaryCompareMinMax setting error");

                foreach (var each in arrString)
                {
                    DllResult resul2 = new DllResult();
                    if (dictValue.TryGetValue(each, out double dbValue))
                    {
                        resul2 = VariableUtility.VarMinMaxCompare(minValue, dbValue, maxValue);
                    }
                    else
                    {
                        resul2.ErrMsg = $"key({each}) not find";
                    }
                    result.ErrMsg += result.ErrMsg;
                }

                if (string.IsNullOrEmpty(result.ErrMsg))
                {
                    result.State = TestStatus.OK;
                }
            }
            catch (Exception ex)
            {
                result.State = TestStatus.NG;
                result.ErrMsg = $"ReadIniFile exception-{ex.Message}";
            }

            return result;
        }

        [AvtcMethodDefAttribute("for TOFCV and ALI check cal.log use", true)]
        public static DllResult Check_CalLog(
            [Description("file Path 1")] object logPath1,
            [Description("file Path 2")] object logPath2,
            [Description("file Path 3")] object logPath3,
            [Description("file Path 4")] object logPath4,
            [Description("file Path 5")] object logPath5,
            [Description("skip check items, splite by ';'")] string skipItems = "",
            [Description("keyword 1")] string keyword1 = "ItemName",
            [Description("keyword 2")] string keyword2 = "UpLimit",
            [Description("keyword 3")] string keyword3 = "LowLimit",
            [Description("keyword 4")] string keyword4 = "VCResult")
        {
            DllResult result = new DllResult(TestStatus.NG);
            object refObj = "";
            result = FileUtility.ReadFile(ref refObj, logPath1, logPath2, logPath3, logPath4, logPath5, false, 1);
            if (result.State != TestStatus.OK)
                return result;
            var itemPattern = new Regex(keyword1 + @"\s *:\s*(.*)");
            var uplimitPattern = new Regex(keyword2 + @"\s*:\s*(.*)");
            var lowlimitPattern = new Regex(keyword3 + @"\s*:\s*(.*)");
            var vcresultPattern = new Regex(keyword4 + @"\s*:\s*(.*)");

            string content = refObj.ToString();

            var itemMatch = itemPattern.Match(content);
            var uplimitMatch = uplimitPattern.Match(content);
            var lowlimitMatch = lowlimitPattern.Match(content);
            var vcresultMatch = vcresultPattern.Match(content);

            if (!itemMatch.Success)
                return new DllResult($"can't find keyword({keyword1})");
            if (!uplimitMatch.Success)
                return new DllResult($"can't find keyword({keyword2})");
            if (!lowlimitMatch.Success)
                return new DllResult($"can't find keyword({keyword3})");
            if (!vcresultMatch.Success)
                return new DllResult($"can't find keyword({keyword4})");

            List<string> lstSkip = new List<string>();
            if (!string.IsNullOrEmpty(skipItems))
            {
                string[] arrTemp = skipItems.Replace(" ", "").Split(new string[] { ";" }, StringSplitOptions.RemoveEmptyEntries);
                lstSkip.AddRange(arrTemp);
            }
            
            var items = itemMatch.Groups[1].Value.Replace("\r", "").Split(';');
            var uplimits = uplimitMatch.Groups[1].Value.Replace("\r", "").Split(';');
            var lowlimits = lowlimitMatch.Groups[1].Value.Replace("\r", "").Split(';');
            var vcresults = vcresultMatch.Groups[1].Value.Replace("\r", "").Split(';');
            if (items.Length != uplimits.Length || uplimits.Length != lowlimits.Length || lowlimits.Length != vcresults.Length)
                return new DllResult($"keyword content length different");

            result.State = TestStatus.NG;
            result.CellResults.Clear();
            DllResult result2 = new DllResult(TestStatus.NG);
            int idx = 0, okCnt = 0;
            StringBuilder sb = new StringBuilder();
            for (; idx < items.Length; idx++)
            {
                int intFind = lstSkip.FindIndex(a => a.ToLower() == items[idx].Replace(" ", "").ToLower());
                if (intFind == 0)
                {
                    okCnt++;
                    continue;
                }
                result.CellResults.Add(new ResultValueClass(items[idx].Trim(), Convert.ToDouble(vcresults[idx].Trim()), VariableComparison.Over, Convert.ToDouble(lowlimits[idx].Trim()), VariableComparison.LessEqual, Convert.ToDouble(uplimits[idx].Trim())));

                //result2 = VariableUtility.VarMinMaxCompare(lowlimits[idx], vcresults[idx], uplimits[idx]);
                //if (result2.State == TestStatus.OK)
                //    okCnt++;
                //else
                //    sb.Append($"{items[idx]}: { result2.ErrMsg},");
            }

            result.State = result.CellResults.All(a => a.OkNg == TestStatus.OK) ? (TestStatus.OK) : TestStatus.NG;
            //if (okCnt == idx)
            //    result.State = TestStatus.OK;

            if (result.State == TestStatus.OK)
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            else
                result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);

            return result;
        }

        [Description("4CR Lab use, will delete, don't use")]
        public static DllResult LabCriteriaCheck(
            [Description("file Path 1")] object criteriaPath1,
            [Description("file Path 2")] object criteriaPath2,
            [Description("file Path 3")] object criteriaPath3,
            [Description("file Path 4")] object criteriaPath4,
            [Description("file Path 5")] object criteriaPath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("input lab result")] string labResult)
        {//
            DllResult result = new DllResult(TestStatus.NG);
            if (string.IsNullOrEmpty(labResult))
                return new DllResult("labResult is empty");
            string criteria = "";
            result = FileUtility.ReadIniFile(criteriaPath1, criteriaPath2, criteriaPath3, criteriaPath4, criteriaPath5, section, key, ref criteria);

            if (result.State != TestStatus.OK)
                return result;
            result.State = TestStatus.NG;
            //labResult = "{\"01Blue\": [-1, -1, -1], \"02Green\": [0.53, 0.21, -0.58], \"03Red\": [0.14, 0.04, -0.09], \"04Yellow\": [1.01, 0.26, -0.71], \"05Magenta\": [0.75, 0.21, -0.57], \"06Cyan\": [0.82, 0.27, -0.59], \"07White\": [0.55, 0.06, -0.16], \"08Neutral8\": [0.51, 0.15, -0.4], \"09Neutral6d5\": [0.19, 0.0, 0.0], \"10Neutral5\": [1.04, 0.28, -0.72], \"11Neutral3d5\": [0.19, 0.0, -0.0], \"12Black\": [0.84, 0.23, -0.57]}";
            //criteria = "{\"1\":[ 0, 30,  30,  45, -65, -40],\"2\":[25, 55, -45, -30,  25,  45],\"3\":[20, 50,  30,  45,  15,  35],\"4\":[60, 90, -20,  -5,  50,  80],\"5\":[25, 55,  50,  35, -30,  -5],\"6\":[20, 50, -10,   5, -35, -15],\"7\":[70,100, -10,  10, -10,  10],\"8\":[60, 90, -10,  10, -10,  10],\"9\":[40, 70, -10,  10, -10,  10],\"10\":[20, 50, -10,  10, -10,  10],\"11\":[10, 40, -10,  10, -10,  10],\"12\":[ 0, 30, -15,  15, -15,  15]}";
            Dictionary<string, double[]> dictResult = new Dictionary<string, double[]>();
            JsonFile.JsonToObject<Dictionary<string, double[]>>(labResult, out dictResult);

            Dictionary<string, double[]> dictCriteria = new Dictionary<string, double[]>();
            JsonFile.JsonToObject<Dictionary<string, double[]>>(criteria, out dictCriteria);

           if(dictResult.Count != dictCriteria.Count || dictResult.Count == 0)
                return new DllResult($"result({dictResult.Count}) and Criteria({dictCriteria.Count}) count different, check setting");

            if (dictResult.ElementAt(0).Value.Length != 3)
                return new DllResult($"result value length ({dictResult.ElementAt(0).Value.Length}) != 3");

            if (dictCriteria.ElementAt(0).Value.Length != 6)
                return new DllResult($"Criteria value length ({dictCriteria.ElementAt(0).Value.Length}) != 3");
            result.NormalMsg += "\r\n";
            bool hasNg = false;
            for (int idx = 0; idx < dictResult.Count; idx++)
            {
                double[] dbResult = dictResult.ElementAt(idx).Value as double[];
                double[] dbcriteria = dictCriteria.ElementAt(idx).Value as double[];
                if (dbcriteria[0] <= dbResult[0] && dbResult[0] <= dbcriteria[1])
                    result.NormalMsg += $"[OK], {dictResult.ElementAt(idx).Key}-1:\t min({dbcriteria[0]}) <= {dbResult[0]} <= max({dbcriteria[1]})\r\n";
                else
                {
                    result.NormalMsg += $"[NG], {dictResult.ElementAt(idx).Key}-1:\t min({dbcriteria[0]}) <= {dbResult[0]} <= max({dbcriteria[1]})\r\n";
                    hasNg = true;
                }
                if (dbcriteria[2] <= dbResult[1] && dbResult[1] <= dbcriteria[3])
                    result.NormalMsg += $"[OK], {dictResult.ElementAt(idx).Key}-2:\t min({dbcriteria[2]}) <= {dbResult[1]} <= max({dbcriteria[3]})\r\n";
                else
                {
                    result.NormalMsg += $"[NG], {dictResult.ElementAt(idx).Key}-2:\t min({dbcriteria[2]}) <= {dbResult[1]} <= max({dbcriteria[3]})\r\n";
                    hasNg = true;
                }
                if (dbcriteria[4] <= dbResult[2] && dbResult[2] <= dbcriteria[5])
                    result.NormalMsg += $"[OK], {dictResult.ElementAt(idx).Key}-3:\t min({dbcriteria[4]}) <= {dbResult[2]} <= max({dbcriteria[5]})\r\n";
                else
                {
                    result.NormalMsg += $"[NG], {dictResult.ElementAt(idx).Key}-3:\t min({dbcriteria[4]}) <= {dbResult[2]} <= max({dbcriteria[5]})\r\n";
                    hasNg = true;
                }
            }

            if (hasNg)
            {
                result.ErrMsg = result.NormalMsg;
                result.NormalMsg = "";
            }
            else
                result.State = TestStatus.OK;

            //File.AppendAllText(@"D:\rdktest.txt", result.NormalMsg + "\r\n");
            //File.AppendAllText(@"D:\rdktest.txt", result.ErrMsg);
            return result;
        }

        [AvtcMethodDefAttribute("C3 SFR use, new method", true)]
        public static DllResult SfrCriteriaCheck(
            [Description("file Path 1")] object criteriaPath1,
            [Description("file Path 2")] object criteriaPath2,
            [Description("file Path 3")] object criteriaPath3,
            [Description("file Path 4")] object criteriaPath4,
            [Description("file Path 5")] object criteriaPath5,
            [Description("section at ini")] string section,
            [Description("key at ini")] string key,
            [Description("file Path 1")] object preFix1,
            [Description("file Path 2")] object preFix2,
            [Description("file Path 3")] object preFix3,
            [Description("file Path 4")] object preFix4,
            [Description("file Path 5")] object preFix5
            ) {

            DllResult result = new DllResult(TestStatus.NG);
            string criteria = "";
            result = FileUtility.ReadIniFile(criteriaPath1, criteriaPath2, criteriaPath3, criteriaPath4, criteriaPath5, section, key, ref criteria);
            string preFix = StringUtility.objectGetString(preFix1);
            preFix += StringUtility.objectGetString(preFix2);
            preFix += StringUtility.objectGetString(preFix3);
            preFix += StringUtility.objectGetString(preFix4);
            preFix += StringUtility.objectGetString(preFix5);
            if (result.State != TestStatus.OK)
                return result;
            result.State = TestStatus.NG;

            Dictionary<string, double> dictResult = new Dictionary<string, double>();
             JsonFile.JsonToObject<Dictionary<string, double>>(criteria, out dictResult);

            result.NormalMsg += "\r\n";


            for (int idx = 0; idx < dictResult.Count; idx++)
            {
                double dbResult = dictResult.ElementAt(idx).Value;
                result.CellResults.Add(new ResultValueClass(preFix + dictResult.ElementAt(idx).Key, dbResult, VariableComparison.Over, 0, VariableComparison.LessEqual, 1));
            }

            var allNg = result.CellResults.FindAll(a => a.OkNg == TestStatus.NG);
            int centerNg = allNg.FindIndex(a => a.Name == "13SFR");
            if (centerNg == -1 && allNg.Count <= 5)
            {
                result.State = TestStatus.OK;
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            }
            else
                result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);
            return result;

        }

        [AvtcMethodDefAttribute("Radar value check", true)]
        public static DllResult RadarValueCheck(
            RightLeftEnum rightLeft,
            [Description("string of radar value")] string radarValue,
            [Description("angle or distance")] DixielRadarCheckTypeEnum checkType,
            [Description("split sign: '=' or ':'")] char splitSign = '=',
            double minValue = 0,
            double maxValue = 0,
            int leastMeetCnt = 5)
        {//
            //radarValue="radar_angle_1=144/rradar_distance_1=530/rradar_angle_2=144/rradar_distance_2 = 530/rradar_angle_3=144/rradar_distance_3=530/rradar_angle_4=144/rradar_distance_4=530/rradar_angle_5=144/rradar_distance_5=530/rradar_angle_6=144/rradar_distance_6=530/rradar_angle_7=144/rradar_distance_7=530"
            DllResult result = new DllResult(TestStatus.NG);
            if (string.IsNullOrEmpty(radarValue))
                return new DllResult("radarValue is empty");
            if (!radarValue.Contains(Environment.NewLine))
                return new DllResult("radarValue not contain newline");

            string[] arrSplit = radarValue.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);
            if (arrSplit.Length < leastMeetCnt)
                return new DllResult($"arrStr.Length({arrSplit.Length}) <  matchCnt({leastMeetCnt})");
            string strTemp = "";
            int matchCnt = 0;

            string keyword = "angle";
            if (checkType == DixielRadarCheckTypeEnum.Distance)
                keyword = "distance";
            DllResult result2 = new DllResult(TestStatus.OK, $"radarValue({radarValue})\r\n");

            foreach (var each in arrSplit)
            {
                int idx = each.ToLower().IndexOf(keyword);
                if (idx < 0)
                    continue;
                idx = each.IndexOf(splitSign);
                if (idx < 0)
                    continue;
                string name = each.Substring(0, idx);
                strTemp = each.Substring(idx+1, each.Length - idx-1);
                if (double.TryParse(strTemp, out double dbVar))
                {
                    if (checkType == DixielRadarCheckTypeEnum.Angle)
                    {
                        if (rightLeft == RightLeftEnum.Right)
                            dbVar = 90 - dbVar;
                        else
                            dbVar = dbVar - 90;
                    }
                    else if (checkType == DixielRadarCheckTypeEnum.Distance)
                    {
                    }
                    if (minValue <= dbVar && dbVar <= maxValue)
                    {
                        if (rightLeft == RightLeftEnum.Right)
                            result.CellResults.Add(new ResultValueClass("Right_" + name, dbVar, minValue, maxValue));
                        else
                            result.CellResults.Add(new ResultValueClass("Left_" + name, dbVar, minValue, maxValue));
                        matchCnt++;
                    }
                }
            }
            if (matchCnt >= leastMeetCnt)
            {
                result.State = TestStatus.OK;
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            }
            else
                result.ErrMsg = $"matchCnt({matchCnt}) < leastMeetCnt{leastMeetCnt}\r\n{radarValue}";

            result.NormalMsg += result2.NormalMsg;
            return result;
        }

        //add by thai 20240731 for check wifi RSSI all value
        [AvtcMethodDefAttribute("Check RSSI: All value", true)]
        public static DllResult RSSIValueCheck(

          [Description("string of RSSI value")] string RSSIValue,
          [Description("RSSI-A or RSSI-B")] DixielRSSICheckTypeEnum checkType,
          [Description("split sign: '=' or ':'")] char splitSign = '=',
          [Description("RSSI Max value")] double minValue = 0,
          [Description("RSSI Min value")] double maxValue = 0,
          [Description("RSSI least Meet Continuous value")] int leastMeetCnt = 5)
        {
            //RSSIValue = "ConnectToSSID=1\r\nPingIP=0\r\nRSSI-A_1=-46\r\nRSSI-B_1=-56\r\nRSSI-A_2=-46\r\nRSSI-B_2=-56\r\nRSSI-A_3=-46\r\nRSSI-B_3=-56\r\nRSSI-A_4=-46\r\nRSSI-B_4=-56\r\nRSSI-A_5=-46\r\nRSSI-B_5=-56\r\nRSSI-A_6=-46\r\nRSSI-B_6=-56\r\nRSSI-A_7=-46\r\nRSSI-B_7=-56\r\nRSSI-A_8=-46\r\nRSSI-B_8=-56\r\nRSSI-A_9=-46\r\nRSSI-B_9=-56\r\nRSSI-A_10=-46\r\nRSSI-B_10=-55\r\nRSSI-A_11=-43\r\nRSSI-B_11=-53\r\nRSSI-A_12=-44\r\nRSSI-B_12=-53\r\nRSSI-A_13=-44\r\nRSSI-B_13=-53\r\nRSSI-A_14=-44\r\nRSSI-B_14=-53\r\nRSSI-A_15=-44\r\nRSSI-B_15=-53\r\nRSSI-A_16=-44\r\nRSSI-B_16=-54\r\nRSSI-A_17=-44\r\nRSSI-B_17=-54\r\nRSSI-A_18=-45\r\nRSSI-B_18=-54\r\nRSSI-A_19=-45\r\nRSSI-B_19=-54\r\nRSSI-A_20=-45\r\nRSSI-B_20=-54\r\n";
            DllResult result = new DllResult(TestStatus.NG);
            if (string.IsNullOrEmpty(RSSIValue))
                return new DllResult("RSSIValue is empty");
            if (!RSSIValue.Contains(Environment.NewLine))
                return new DllResult("RSSIValue not contain newline");

            string[] arrSplit = RSSIValue.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);
            if (arrSplit.Length < leastMeetCnt)
                return new DllResult($"arrStr.Length({arrSplit.Length}) <  matchCnt({leastMeetCnt})");
            string strTemp = "";
            string name = "";
            int matchCnt = 0;

            string keyword = "RSSI-A";
            if (checkType == DixielRSSICheckTypeEnum.RSSIA)
                keyword = "RSSI-B";
            else if(checkType == DixielRSSICheckTypeEnum.RSSI){
                keyword = "RSSI";
            }
            DllResult result2 = new DllResult(TestStatus.OK, $"RSSIValue({RSSIValue})\r\n");

            foreach (var each in arrSplit)
            {
                int idx = each.IndexOf(keyword);
                if (idx < 0)
                    continue;
                idx = each.IndexOf(splitSign);
                if (idx < 0)
                    continue;
                name = each.Substring(0, idx);
                strTemp = each.Substring(idx + 1, each.Length - idx - 1);
                //get RSSI item 
                string strTemp2 = each.Substring(0, idx);
                if (double.TryParse(strTemp, out double dbVar))
                {
                    result.CellResults.Add(new ResultValueClass(name, dbVar, minValue, maxValue));
                    //if (minValue <= dbVar && dbVar <= maxValue)
                    //{
                        
                    //    result2.NormalMsg += $"{strTemp2}: min({minValue}) <= ({dbVar}) <= max({maxValue})\r\n";
                    //    matchCnt++;
                    //}
                    //else
                    //{
                    //    result2.NormalMsg += $"{strTemp2}: min({minValue}) <= ({dbVar}) <= max({maxValue}) ERR\r\n";
                    //    result2.State = TestStatus.NG;
                    //    //break;
                    //}
                }
            }
            var allOk = result.CellResults.FindAll(a => a.OkNg == TestStatus.OK);
            var allNg = result.CellResults.FindAll(a => a.OkNg == TestStatus.NG);
            //if (result2.State == TestStatus.NG)
            //{
            //    //result = new DllResult($"matchCnt({matchCnt}) < leastMeetCnt{leastMeetCnt}\r\n");
            //    result.NormalMsg += result2.NormalMsg;
            //    return result;
            //}
            if (allOk.Count >= leastMeetCnt)
                result.NormalMsg = $"matchCnt({matchCnt}) >= leastMeetCnt({leastMeetCnt})\r\n";
            else
                result.NormalMsg = $"matchCnt({matchCnt}) < leastMeetCnt({leastMeetCnt})\r\n";
            strTemp = JsonFile.ObjectToJsonString(result.CellResults);
            result.NormalMsg += strTemp;
            return result;
        }


        //[Description("Check RSSI: All value")]
        //public static DllResult RSSIValueCheck(

        //[Description("string of RSSI value")] string[] RSSIValue,
        //[Description("RSSI-A or RSSI-B")] DixielRSSICheckTypeEnum checkType,
        //[Description("split sign: '=' or ':'")] char splitSign = '=',
        //[Description("RSSI Max value")] double minValue = 0,
        //[Description("RSSI Min value")] double maxValue = 0,
        //[Description("RSSI least Meet Continuous value")] int leastMeetCnt = 5)
        //{
        //    //RSSIValue="ConnectToSSID=1/rPingIP = 1/rRSSI - A_1 = -16/rRSSI - B_1 = -27/rRSSI - A_2 = -16/rRSSI - B_2 = -28/rRSSI - A_3 = -16/rRSSI - B_3 = -27/rRSSI - A_4 = -16/rRSSI - B_4 = -27"
        //    DllResult result = new DllResult(TestStatus.NG);
        //    if (RSSIValue.Length==0)
        //        return new DllResult("RSSIValue is empty");
           

           
        //    if (RSSIValue.Length < leastMeetCnt)
        //        return new DllResult($"arrStr.Length({RSSIValue.Length}) <  matchCnt({leastMeetCnt})");
        //    string strTemp = "";
        //    int matchCnt = 0;

        //    string keyword = "RSSI-A";
        //    if (checkType == DixielRSSICheckTypeEnum.RSSIA)
        //        keyword = "RSSI-B";
        //    else if (checkType == DixielRSSICheckTypeEnum.RSSI)
        //    {
        //        keyword = "RSSI";
        //    }
        //    DllResult result2 = new DllResult(TestStatus.OK, $"RSSIValue({RSSIValue})\r\n");

        //    foreach (var each in RSSIValue)
        //    {
        //        int idx = each.IndexOf(keyword);
        //        if (idx < 0)
        //            continue;
        //        idx = each.IndexOf(splitSign);
        //        if (idx < 0)
        //            continue;
        //        strTemp = each.Substring(idx + 1, each.Length - idx - 1);
        //        //get RSSI item 
        //        string strTemp2 = each.Substring(0, idx);
        //        if (double.TryParse(strTemp, out double dbVar))
        //        {

        //            if (minValue <= dbVar && dbVar <= maxValue)
        //            {
        //                result2.NormalMsg += $"{strTemp2}: min({minValue}) <= ({dbVar}) <= max({maxValue})\r\n";
        //                matchCnt++;
        //            }
        //            else
        //            {
        //                result2.NormalMsg += $"{strTemp2}: min({minValue}) <= ({dbVar}) <= max({maxValue}) ERR\r\n";
        //                result2.State = TestStatus.NG;
        //                //break;
        //            }
        //        }
        //    }
        //    if (result2.State == TestStatus.NG)
        //    {
        //        //result = new DllResult($"matchCnt({matchCnt}) < leastMeetCnt{leastMeetCnt}\r\n");
        //        result.NormalMsg += result2.NormalMsg;
        //        return result;
        //    }
        //    else if (matchCnt >= leastMeetCnt)
        //        result = new DllResult(TestStatus.OK, $"matchCnt({matchCnt}) >= leastMeetCnt{leastMeetCnt}\r\n");
        //    else
        //        result = new DllResult($"matchCnt({matchCnt}) < leastMeetCnt{leastMeetCnt}\r\n");

        //    result.NormalMsg += result2.NormalMsg;
        //    return result;
        //}

        public static string AfterMainFormInit(params string[] args)//string sn, string station, string time
        {
            return args[CallOutDef.PreFix_SN] + "_" + args[CallOutDef.PreFix_Station] + "_" + args[CallOutDef.PreFix_Time] + ".";
        }

        public static string InitPreFix(params string[] args)//string sn, string station, string time
        {
            return args[CallOutDef.PreFix_SN] + "_" + args[CallOutDef.PreFix_Station] + "_" + args[CallOutDef.PreFix_Time] + ".";
        }

        public static void SummaryResultCallOut(List<ResultValueClass> summaryResults, MachineInfoStruct machineInfo, params string[] args)
        {
            StringBuilder sbHeader = new StringBuilder();
            StringBuilder sbMaxLmt = new StringBuilder();
            StringBuilder sbMinLmt = new StringBuilder();
            StringBuilder sbErrCode = new StringBuilder();
            StringBuilder sbResult = new StringBuilder();
            sbHeader.Append("SeqNum,Status,Comment,ErrorLine,ErrorCode,FailValue,Test_Start_Time,UnixTime,DurationTime,");
            string mac = "MAC add:" + machineInfo.Mac.Replace(":", "");
            machineInfo.ProductionDate = DateTime.Now;//rdkremove
            string strT =$",T,{machineInfo.ProductionDate.ToString("MM/dd/yyyy HH:mm")}, {mac}";//"yyyyMMdd_HHmmss"
            sbMaxLmt.Append(",U,,,,,,,,");
            sbMinLmt.Append(",L,,,,,,,,");
            sbErrCode.Append(",E,,,,,,,,");
            string strS = $",#S,,{machineInfo.IP},,SCRIPT_VER:{machineInfo.ScriptVersion}";
            string strP = $",#P,{machineInfo.ScriptName}";
            string strB = $",#B,{machineInfo.BU},{machineInfo.Project},{machineInfo.Station},{machineInfo.Stage}";
            string strD = $",#D,{machineInfo.DefaultOwner}, {machineInfo.SoftwareBuildTime},{machineInfo.SoftwareVersion}";
            long unixTime = (long)(machineInfo.TestStartTime.ToUniversalTime().Subtract(new DateTime(1970, 1, 1))).TotalSeconds;
            string resultPreFix = $",P,,,,,{machineInfo.TestStartTime.ToString("HH:mm:ss")},{unixTime},{machineInfo.SpendTime.TotalSeconds.ToString("##0.00")},";
            
            ResultValueClass NgItem = null;
            for (int idx = 0; idx < summaryResults.Count; idx++)
            {
                if (summaryResults[idx].OkNg == TestStatus.NG)
                {
                    if (NgItem == null)
                    {
                        NgItem = summaryResults[idx];
                        resultPreFix = $",F,{NgItem.Name},,{NgItem.ErrCode},{NgItem.Value},{machineInfo.TestStartTime.ToString("HH:mm:ss")},{unixTime},{machineInfo.SpendTime.TotalSeconds.ToString("##0.00")},";
                    }
                }
                sbHeader.Append(summaryResults[idx].Name + ",");
                sbMaxLmt.Append(summaryResults[idx].MaxLimit + ",");
                sbMinLmt.Append(summaryResults[idx].MinLimit + ",");
                sbErrCode.Append(summaryResults[idx].ErrCode + ",");
                sbResult.Append(summaryResults[idx].Value + ",");
            }

            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", sbHeader.ToString() + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", strT + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", sbMaxLmt.ToString() + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", sbMinLmt.ToString() + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", sbErrCode.ToString() + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", strS + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", strP + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", strB + "\r\n");
            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", strD + "\r\n");

            File.AppendAllText(args[CallOutDef.LogPath] + args[CallOutDef.FilePreFix] + "Summary.csv", resultPreFix + sbResult.ToString() + "\r\n");
        }

        public static DllResult cpuTemperatureDetect(
        [Description("file Path 1")] object logPath1,
        [Description("file Path 2")] object logPath2,
        [Description("file Path 3")] object logPath3,
        [Description("file Path 4")] object logPath4,
        [Description("file Path 5")] object logPath5,

        [Description("keyword 1")] string keyword1 = "ItemName"

             )
        {
            DllResult result = new DllResult(TestStatus.NG);
            object refObj = "";
            result = FileUtility.ReadFile(ref refObj, logPath1, logPath2, logPath3, logPath4, logPath5, false, 1);
            if (result.State != TestStatus.OK)
                return result;
            var itemPattern = new Regex(keyword1 + @"*,*");

            string content = refObj.ToString();

            var itemMatch = itemPattern.Match(content);

            if (!itemMatch.Success)
                return new DllResult($"can't find keyword({keyword1})");

            //initial
            result.ErrMsg += "[CPU Temperature] \n";
            //==============
            // Split content by lines
            var lines = content.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length == 0)
                return new DllResult("Log file content is insufficient.");

            // Flatten all values into a single string array
            List<string> allValues = new List<string>();
            foreach (var line in lines)
            {
                result.NormalMsg += line + "\n"; //txt log 

                if (!line.Contains("====reboot===="))
                {
                    allValues.AddRange(line.Split(',').Select(value => value.Trim()));
                }
            }

 
            //=================================================================

            result.State = TestStatus.OK;
            result.CellResults.Clear();
            int okCnt = 0;

            // 
            foreach (string itemValue in allValues)
            {

                if (!itemValue.Equals(""))
                {
                    //13
                    if (okCnt % 13 != 0)
                    {
                        float itemValue_tmp = float.Parse(itemValue);
                     
                  
                            if (itemValue_tmp >= 95)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "CPU Temperatue:" + itemValue_tmp + " >= 95 degree \n";
                            }
                        

                    }
                    okCnt++;

                }

            }


            return result;
        }
        public static DllResult SEN66Log(
        // public static DllResult Check_CalLog(
        [Description("file Path 1")] object logPath1,
        [Description("file Path 2")] object logPath2,
        [Description("file Path 3")] object logPath3,
        [Description("file Path 4")] object logPath4,
        [Description("file Path 5")] object logPath5,
        //[Description("skip check items, splite by ';'")] string skipItems = "",
        [Description("keyword 1")] string keyword1 = "ItemName"


        )

        {
            DllResult result = new DllResult(TestStatus.NG);
            object refObj = "";
            result = FileUtility.ReadFile(ref refObj, logPath1, logPath2, logPath3, logPath4, logPath5, false, 1);
            if (result.State != TestStatus.OK)
                return result;
            var itemPattern = new Regex(keyword1 + @"*,*");

            string content = refObj.ToString();

            var itemMatch = itemPattern.Match(content);

            if (!itemMatch.Success)
                return new DllResult($"can't find keyword({keyword1})");

            //initial
            result.ErrMsg += "[SEN66] \n";
           //==============
           // Split content by lines
           var lines = content.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length == 0)
                return new DllResult("Log file content is insufficient.");

            // Flatten all values into a single string array
            List<string> allValues = new List<string>();
            foreach (var line in lines)
            {
                result.NormalMsg += line +"\n"; //txt log 

                if (!line.Contains("====reboot===="))
                {
                    allValues.AddRange(line.Split(',').Select(value => value.Trim()));
                }
            }
            //time,PM1.0,PM2.5,PM4.0,PM10.0,humidity,temperature,voc,nox,co2
            /*
              time,        // 時間
              PM1_0,       // PM1.0
              PM2_5,       // PM2.5
              PM4_0,       // PM4.0
              PM10_0,      // PM10.0
              humidity,    // 濕度
              temperature, // 溫度
              voc,         // 揮發性有機化合物
              nox,         // 氮氧化物
              co2          // 二氧化碳
              */
            /*
                2024-09-16-18-16-30,5.0 ,5.2 ,5.2 ,5.2 ,58.93 ,25.105 ,111.0 ,1.0 ,983.0
                2024-09-16-18-17-30,5.0 ,5.2 ,5.2 ,5.2 ,59.05 ,25.11 ,112.0 ,1.0 ,983.0
                2024-09-16-18-18-30,5.6 ,5.9 ,5.9 ,5.9 ,58.84 ,25.115 ,113.0 ,1.0 ,984.0 
 
             PM2_5: >35 μg/m³
             PM10: >50 μg/m³
             VOC: >500 ppb
             NOx: >100 ppb
             CO2: >1000 ppm

              humidity<30   ||   humidity>70
            temperature<5   ||   temperature>40
  
             */
            //=================================================================

            result.State = TestStatus.OK;
            result.CellResults.Clear();
            int okCnt = 0;
            //StringBuilder sb = new StringBuilder();

  
            // 
            foreach (string itemValue in allValues)
            {

                if (!itemValue.Equals(""))
                {
                    if (okCnt >= 10 && okCnt%10 !=0)
                    {
                        float itemValue_tmp = float.Parse(itemValue);
                        //PM2.5
                        if (okCnt % 10 == 2)
                        {
                            if (itemValue_tmp >= 35)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " PM2_5:" + itemValue_tmp + " >35 μg/m³ \n";
                            }
                        }
                        //PM10
                        if (okCnt % 10 == 4)
                        {
                            if (itemValue_tmp >= 50)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " PM10:" + itemValue_tmp + "  >50 μg/m³ \n";
                            }
                        }
                        //humidity
                        if (okCnt % 10 == 5)
                        {
                            if (itemValue_tmp <= 30 || itemValue_tmp >= 70)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "humidity =" + itemValue_tmp + "\n";
                                result.ErrMsg += "humidity<30 || humidity>70 \n";
                            }
                        }
                        //temperature
                        if (okCnt % 10 == 6)
                        {
                            if (itemValue_tmp <= 5 || itemValue_tmp >= 40)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "temperature =" + itemValue_tmp + "\n";
                                result.ErrMsg += "temperature<5 || temperature>40 \n";
                            }
                        }
                        //VOC
                        if (okCnt % 10 == 7)
                        {
                            if (itemValue_tmp  >= 500)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "VOC:" + itemValue_tmp + " >500 ppb \n";
                            }
                        }
                        //NOx
                        if (okCnt % 10 == 8)
                        {
                            if (itemValue_tmp >= 100)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "NOx:" + itemValue_tmp + " >100 ppb \n";
                            }
                        }
                        //CO2
                        if (okCnt % 10 == 9)
                        {
                            if (itemValue_tmp >= 1000)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " CO2:" + itemValue_tmp + " > 1000 ppm \n";
                            }
                        }
                    }
                    okCnt++;
                    
                }

            }
         

            //============
            //  if (okCnt != 0)
            //   result.State = TestStatus.OK;
            //       else
            // result.State = TestStatus.NG;

           // if (result.State == TestStatus.OK)
             //   result.NormalMsg += "[PASS] \n";//JsonFile.ObjectToJsonString(result.CellResults);
            //else
              //  result.ErrMsg += "[FAIL] \n"; //JsonFile.ObjectToJsonString(result.CellResults);

            return result;
        }

        public static DllResult cpuTemperatureDetectAdbCat(
          [Description("file Path 1")] object logString1,
          [Description("file Path 2")] object logString2,
          [Description("file Path 3")] object logString3,
          [Description("file Path 4")] object logString4,
          [Description("file Path 5")] object logString5,

          [Description("keyword 1")] string keyword1 = "ItemName"

               )
        {
            string adbCatLog = "";
            adbCatLog += logString1;
            adbCatLog += logString2;
            adbCatLog += logString3;
            adbCatLog += logString4;
            adbCatLog += logString5;

            DllResult result = new DllResult(TestStatus.NG);
            //object refObj = "";
            //result = FileUtility.ReadFile(ref refObj, logPath1, logPath2, logPath3, logPath4, logPath5, false, 1);
            if (string.IsNullOrEmpty(adbCatLog))
            {
                result.State = TestStatus.NG;
                result.ErrMsg = "string IsNullOrEmpty";
                result.ErrCode = AmtranErrDef.A22_BURNIN_ROOM_TEST_FAIL;

                return result;
            }
            else
            {
                result.State = TestStatus.OK;

            }

           // if (result.State != TestStatus.OK)
             //   return result;
            var itemPattern = new Regex(keyword1 + @"*,*");

            //string content = refObj.ToString();
            string content = adbCatLog;

            var itemMatch = itemPattern.Match(content);

            if (!itemMatch.Success)
                return new DllResult($"can't find keyword({keyword1})");

            //initial
            result.ErrMsg += "[CPU Temperature] \n";
            //==============
            // Split content by lines
            var lines = content.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length == 0)
                return new DllResult("Log file content is insufficient.");

            // Flatten all values into a single string array
            List<string> allValues = new List<string>();
            foreach (var line in lines)
            {
                result.NormalMsg += line + "\n"; //txt log 

                if (!line.Contains("====reboot===="))
                {
                    allValues.AddRange(line.Split(',').Select(value => value.Trim()));
                }
            }


            //=================================================================

            result.State = TestStatus.OK;
            result.CellResults.Clear();
            int okCnt = 0;

            // 
            foreach (string itemValue in allValues)
            {

                if (!itemValue.Equals(""))
                {
                    //13
                    //if (okCnt % 13 != 0)
                    
                        float itemValue_tmp;
                        string timestamp = "";
                        bool NotFloatFlag =false;
                        if (float.TryParse(itemValue, out itemValue_tmp))
                        {
                            // 成功解析為浮點數，這裡可以繼續使用 itemValue_tmp
                            itemValue_tmp = float.Parse(itemValue);
                            NotFloatFlag = true;
                        }
                        else
                        {
                            // itemValue 不是有效的浮點數形式，可以在這裡處理錯誤的情況
                            Console.WriteLine("無法解析為浮點數，請檢查輸入的值。");
                             timestamp = itemValue;
                        }

                        if (NotFloatFlag == true)
                        {

                            if (itemValue_tmp >= 95)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " CPU Temperatue: " + itemValue_tmp + " >= 95 degree \n";
                                result.ErrCode = AmtranErrDef.A22_BURNIN_ROOM_TEST_FAIL;
                            }
                            else
                            {
                            result.State = TestStatus.OK;
                            }

                            if (result.State == TestStatus.NG)
                            {
                                result.ErrMsg += "=====[" + timestamp + "]=====" + "\n";
                            }

                        }
                     

                    okCnt++;

                }

            }


            return result;
        }
        public static DllResult SEN66LogAdbCat(
        // public static DllResult Check_CalLog(
        [Description("file Path 1")] object logString1,
        [Description("file Path 2")] object logString2,
        [Description("file Path 3")] object logString3,
        [Description("file Path 4")] object logString4,
        [Description("file Path 5")] object logString5,
        //[Description("skip check items, splite by ';'")] string skipItems = "",
        [Description("keyword 1")] string keyword1 = "ItemName"


        )

        {
            string adbCatLog = "";
            adbCatLog += logString1;
            adbCatLog += logString2;
            adbCatLog += logString3;
            adbCatLog += logString4;
            adbCatLog += logString5;

            DllResult result = new DllResult(TestStatus.NG);
            // object refObj = "";
            //result = FileUtility.ReadFile(ref refObj, logPath1, logPath2, logPath3, logPath4, logPath5, false, 1);
            if (string.IsNullOrEmpty(adbCatLog))
            {
                result.State = TestStatus.NG;
                result.ErrMsg = "string IsNullOrEmpty";
                result.ErrCode = AmtranErrDef.A22_BURNIN_ROOM_TEST_FAIL;

                return result;
            }
            else
            {
                result.State = TestStatus.OK;

            }
            // if (result.State != TestStatus.OK)
            // return result;
            var itemPattern = new Regex(keyword1 + @"*,*");

            //string content = refObj.ToString();
            string content = adbCatLog;

            var itemMatch = itemPattern.Match(content);

            if (!itemMatch.Success)
                return new DllResult($"can't find keyword({keyword1})");

            //initial
            result.ErrMsg += "[SEN66] \n";
            //==============
            // Split content by lines
            var lines = content.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
            if (lines.Length == 0)
                return new DllResult("Log file content is insufficient.");

            // Flatten all values into a single string array
            List<string> allValues = new List<string>();
            foreach (var line in lines)
            {
                result.NormalMsg += line + "\n"; //txt log 

                if (!line.Contains("====reboot===="))
                {
                    allValues.AddRange(line.Split(',').Select(value => value.Trim()));
                }
            }
            //time,PM1.0,PM2.5,PM4.0,PM10.0,humidity,temperature,voc,nox,co2
            /*
              time,        // 時間
              PM1_0,       // PM1.0
              PM2_5,       // PM2.5
              PM4_0,       // PM4.0
              PM10_0,      // PM10.0
              humidity,    // 濕度
              temperature, // 溫度
              voc,         // 揮發性有機化合物
              nox,         // 氮氧化物
              co2          // 二氧化碳
              */
            /*
                2024-09-16-18-16-30,5.0 ,5.2 ,5.2 ,5.2 ,58.93 ,25.105 ,111.0 ,1.0 ,983.0
                2024-09-16-18-17-30,5.0 ,5.2 ,5.2 ,5.2 ,59.05 ,25.11 ,112.0 ,1.0 ,983.0
                2024-09-16-18-18-30,5.6 ,5.9 ,5.9 ,5.9 ,58.84 ,25.115 ,113.0 ,1.0 ,984.0 
 
             PM2_5: >35 μg/m³
             PM10: >50 μg/m³
             VOC: >500 ppb
             NOx: >100 ppb
             CO2: >1000 ppm

              humidity<30   ||   humidity>70
            temperature<5   ||   temperature>40
  
             */
            //=================================================================

            result.State = TestStatus.OK;
            result.CellResults.Clear();
            int okCnt = 0;
            //StringBuilder sb = new StringBuilder();


            // 
            foreach (string itemValue in allValues)
            {

                if (!itemValue.Equals(""))
                {
                   
                    
                        float itemValue_tmp;
                        string timestamp = "";
                        bool NotfloatFlag = false;
                        if (float.TryParse(itemValue, out itemValue_tmp))
                        {
                            // 成功解析為浮點數，這裡可以繼續使用 itemValue_tmp
                            itemValue_tmp = float.Parse(itemValue);
                        }
                        else
                        {
                            // itemValue 不是有效的浮點數形式，可以在這裡處理錯誤的情況
                            // Console.WriteLine("無法解析為浮點數，請檢查輸入的值。");
                            NotfloatFlag = true;
                            timestamp = itemValue;
                        }

                    if (NotfloatFlag == false)
                    {
                        //PM2.5
                        if (okCnt % 10 == 2)
                        {
                            if (itemValue_tmp >= 35)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " PM2_5: " + itemValue_tmp + " >= 35 μg/m³ \n";
                            }
                            else 
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //PM10
                        if (okCnt % 10 == 4)
                        {
                            if (itemValue_tmp >= 50)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " PM10: " + itemValue_tmp + "  >= 50 μg/m³ \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //humidity
                        if (okCnt % 10 == 5)
                        {
                            if (itemValue_tmp <= 30 || itemValue_tmp >= 70)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "humidity = " + itemValue_tmp + "\n";
                                result.ErrMsg += "humidity<= 30 || humidity>= 70 \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //temperature
                        if (okCnt % 10 == 6)
                        {
                            if (itemValue_tmp <= 5 || itemValue_tmp >= 40)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "temperature = " + itemValue_tmp + "\n";
                                result.ErrMsg += "temperature<= 5 || temperature>= 40 \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //VOC
                        if (okCnt % 10 == 7)
                        {
                            if (itemValue_tmp >= 500)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "VOC: " + itemValue_tmp + " >= 500 ppb \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //NOx
                        if (okCnt % 10 == 8)
                        {
                            if (itemValue_tmp >= 100)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += "NOx: " + itemValue_tmp + " >= 100 ppb \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }
                        //CO2
                        if (okCnt % 10 == 9)
                        {
                            if (itemValue_tmp >= 1000)
                            {
                                result.State = TestStatus.NG;
                                result.ErrMsg += " CO2: " + itemValue_tmp + " >= 1000 ppm \n";
                            }
                            else
                            {
                                result.State = TestStatus.OK;
                            }
                        }

                        if (result.State == TestStatus.NG)
                        {
                            result.ErrMsg += "=====[" + timestamp + "]=====" + "\n";
                            result.ErrCode = AmtranErrDef.A22_BURNIN_ROOM_TEST_FAIL;
                        }
                    }
                    okCnt++;

                }

            }


            //============
            //  if (okCnt != 0)
            //   result.State = TestStatus.OK;
            //       else
            // result.State = TestStatus.NG;

            // if (result.State == TestStatus.OK)
            //   result.NormalMsg += "[PASS] \n";//JsonFile.ObjectToJsonString(result.CellResults);
            //else
            //  result.ErrMsg += "[FAIL] \n"; //JsonFile.ObjectToJsonString(result.CellResults);

            return result;
        }
    }

    public enum RightLeftEnum
    {
        Right,
        Left
    }

    public enum DixielRadarCheckTypeEnum
    {
        Angle,
        Distance
    }
    public enum DixielRSSICheckTypeEnum
    {
        RSSIA,
        RSSIB,
        RSSI
    }

    public class MtfSpecStruct
    {
        public string Key = "";
        public double minValue = 0;
        public double maxValue = 0;
        public MtfSpecStruct(string key, double min, double max)
        {
            Key = key;
            minValue = min;
            maxValue = max;
        }
    }
}
