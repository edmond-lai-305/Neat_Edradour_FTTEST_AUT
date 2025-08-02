using System;
using System.CodeDom;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using CommonDefine;
using CommonUtility;

namespace AvtcExFunc
{
    public class StringUtility
    {
        [EventIgnoreFlag]
        public static string objectGetString(object str1)
        {
            string strTemp = "";
            if (str1 != null && str1 != System.DBNull.Value)
            {
                Type tpe = str1.GetType();
                if (tpe.IsArray)
                {

                    foreach (var each in str1 as Array)
                    {
                        strTemp += each.ToString() + ",";
                    }
                    strTemp = strTemp.Remove(strTemp.Length - 1, 1);
                }
                else if (!str1.ToString().Contains("System.Object"))
                    strTemp = str1.ToString();
            }
            return strTemp;
        }

        [Description("returnString = setString")]
        public static DllResult SetString(
            [Description("input string")] ref string returnString, 
            [Description("set string")] string setString = "")
        {
            DllResult result = new DllResult();
            returnString = setString;
            result.State = TestStatus.OK;
            result.NormalMsg = $"returnString({returnString})";
            return result;
        }

        [Description("Clear returnString[]")]
        public static DllResult ClearStringArray(
            [Description("input string")] ref string[] returnString)
        {
            DllResult result = new DllResult();
            if (returnString == null)
            {
                result.ErrMsg = "returnString is null";
                result.State = TestStatus.NG;
                return result;
            }
            for (int idx = 0; idx < returnString.Length; idx++)
            {
                returnString[idx] = "";
            }
            result.State = TestStatus.OK;
            return result;
        }

        [Description("string compare by Comparison")]
        public static DllResult StringCompare(
            [Description("string 1")] string string1 = "", 
            [Description("string 2")] string string2 = "", 
            [Description("StringComparison")] StringComparison option = StringComparison.OrdinalIgnoreCase,
            [Description("Compare equal return status")] TestStatus sameOutStates = TestStatus.OK,
            [Description("if NG then delay ?mS")] int failDelayMs = 0)
        {
            DllResult result = new DllResult();
            //if (string.IsNullOrEmpty(string1) && string.IsNullOrEmpty(string2))
            //{
            //    if (sameOutStates == TestStatus.OK)
            //        return new DllResult(TestStatus.OK);
            //    else
            //        return new DllResult($"sameOutStates:{sameOutStates}, string1 and string2 is empty");
            //}
            if (string1 == null)
                string1 = "";
            if (string2 == null)
                string2 = "";
            string1 = string1.Trim();
            string2 = string2.Trim();
            if (sameOutStates == TestStatus.OK)
                result.State = string.Compare(string1, string2, option) == 0 ? TestStatus.OK : TestStatus.NG;
            else
                result.State = string.Compare(string1, string2, option) == 0 ? TestStatus.NG : TestStatus.OK;

            if (result.State == TestStatus.OK)
                result.NormalMsg = $"sameOutStates:{sameOutStates}, '{string1}' <=> '{string2}'";
            else
            {
                result.ErrMsg = $"sameOutStates:{sameOutStates}, '{string1}' <=> '{string2}'";
                Thread.Sleep(failDelayMs);
            }
            return result;
        }

        [Description("string contain (keyword) ")]
        public static DllResult StringContain(
            [Description("input string")] string inString = "",
            [Description("keyword")] string keyword = "",
            [Description("StringComparison")] StringComparison option = StringComparison.OrdinalIgnoreCase,
            [Description("if contain return Status")] TestStatus containOutStates = TestStatus.OK)
        {
            DllResult result = new DllResult();
            switch (option)
            {
                case StringComparison.Ordinal:
                case StringComparison.CurrentCulture:
                case StringComparison.InvariantCulture:
                    if (containOutStates == TestStatus.OK)
                        result.State = inString.Contains(keyword) ? TestStatus.OK : TestStatus.NG;
                    else
                        result.State = inString.Contains(keyword) ? TestStatus.NG : TestStatus.OK;
                    break;

                case StringComparison.OrdinalIgnoreCase:
                case StringComparison.CurrentCultureIgnoreCase:
                case StringComparison.InvariantCultureIgnoreCase:
                    if (containOutStates == TestStatus.OK)
                        result.State = inString.ToLower().Contains(keyword.ToLower()) ? TestStatus.OK : TestStatus.NG;
                    else
                        result.State = inString.ToLower().Contains(keyword.ToLower()) ? TestStatus.NG : TestStatus.OK;
                    break;
            }
            if (result.State == TestStatus.OK)
                result.NormalMsg = $"containOutStates{containOutStates}, find keyword({keyword})";
            else
                result.ErrMsg = $"containOutStates{containOutStates},  can't find keyword({keyword})";
            return result;
        }

        [AvtcMethodDefAttribute("Input string contains keyword(json string of array string)", true)]
        public static DllResult StringMatchCountThenCompare(
            [Description("input string")] string inString = "",
            [Description("json string of array string")] string keyword = "",
            [Description("String Comparison")] StringComparison option = StringComparison.OrdinalIgnoreCase,
            [Description("if contain return Status")] int compareCnt = 1,
            [Description("if contain return Status")] VariableComparison compareOperate = VariableComparison.OverEqual,
            [Description("if contain return Status")] TestStatus containOutStates = TestStatus.OK
            )
        {
            DllResult result = new DllResult(TestStatus.NG);
            string matchDevice = "";
            //"Bus 001 Device 001: ID 1d6b:0002  \r\nBus 002 Device 001: ID 1d6b:0003"
            //"Bus 001 Device 001: ID 1d6b:0002  \r\nBus 002 Device 001: ID 1d6b:0003  \r\n Bus 002 Device 002: ID 0951:1666"
            List<string> lstStr = new List<string>();
            if (inString.Contains(Environment.NewLine))
            {
                string[] arrStr = inString.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);
                lstStr.AddRange(arrStr);
            }

            int cnt = 0;
            if (keyword.Contains("["))
            {
                JsonFile.JsonToObject<string[]>(keyword, out string[] arrKeyword);
                foreach(var each in lstStr)
                {
                    if (arrKeyword.Any(x => each.Contains(x)))
                    {
                        matchDevice += $"{each.Trim()}, ";
                        result.CellResults.Add(new ResultValueClass(cnt.ToString(), each.Trim()));
                        cnt++;
                    }
                }
            }
            else
            {
                foreach (var each in lstStr)
                {
                    if (each.Contains(keyword))
                    {
                        matchDevice += $"{each.Trim()}, ";
                        result.CellResults.Add(new ResultValueClass(cnt.ToString(), each.Trim()));
                        cnt++;
                    }
                }
            }
                
            bool compareOk = false;
            switch (compareOperate)
            {
                case VariableComparison.Less:
                    compareOk = cnt < compareCnt;
                    break;

                case VariableComparison.LessEqual:
                    compareOk = cnt <= compareCnt;
                    break;

                case VariableComparison.Over:
                    compareOk = cnt > compareCnt;
                    break;

                case VariableComparison.OverEqual:
                    compareOk = cnt >= compareCnt;
                    break;

                case VariableComparison.Equal:
                    compareOk = cnt == compareCnt;
                    break;

                case VariableComparison.NotEqual:
                    compareOk = cnt != compareCnt;
                    break;
            }

            if (compareOk)
                result.NormalMsg = $"matchCnt({cnt}) >= compareCnt({compareCnt}), Device({matchDevice})";
            else
                result.ErrMsg = $"matchCnt({cnt}) >= compareCnt({compareCnt}), Device({matchDevice})";

            if (containOutStates == TestStatus.OK)
                result.State = compareOk ? TestStatus.OK : TestStatus.NG;
            else
                result.State = compareOk ? TestStatus.NG : TestStatus.OK;


            return result;
        }

        [Description("Return keyword Index in string 1")]
        public static DllResult StringIndex(
            [Description("input string")] string inString, 
            [Description("keyword")] string keyword, 
            ref int index)
        {
            DllResult result = new DllResult();
            index = -1;
            if (!string.IsNullOrEmpty(inString) && !string.IsNullOrEmpty(keyword))
            {
                index = inString.IndexOf(keyword);
                result.NormalMsg = $"keyword at {index}";
                result.State = TestStatus.OK;
            }
            else
            {
                result.ErrMsg = "input parameter is empty";
                result.State = TestStatus.NG;
            }

            return result;
        }

        [Description("Replace string")]
        public static DllResult StringReplace(
            [Description("input string")] string inString, 
            [Description("old string")] string oldString, 
            [Description("new string")] string newString, 
            ref string returnString)
        {
            DllResult result = new DllResult();

            if (!string.IsNullOrEmpty(inString) && !string.IsNullOrEmpty(oldString))
            {
                returnString = inString.Replace(oldString, newString);
                result.State = TestStatus.OK;
                result.NormalMsg = $"inString({inString}) replace ({oldString})";
            }
            else
            {
                result.ErrMsg = "input parameter is empty";
                result.State = TestStatus.NG;
            }

            return result;
        }

        [Description("String combine: returnString = str1 + str2 + str3 + str4 + str5 + str6 + str7 + str8")]
        public static DllResult StringConcat(
            [Description("return combine string")] ref string returnString,
            [Description("input string")] object str1 = null,
            [Description("input string")] object str2 = null,
            [Description("input string")] object str3 = null,
            [Description("input string")] object str4 = null,
            [Description("input string")] object str5 = null,
            [Description("input string")] object str6 = null,
            [Description("input string")] object str7 = null,
            [Description("input string")] object str8 = null
            )
        {
            DllResult result;
            returnString = "";
            returnString = objectGetString(str1);
            returnString += objectGetString(str2);
            returnString += objectGetString(str3);
            returnString += objectGetString(str4);
            returnString += objectGetString(str5);
            returnString += objectGetString(str6);
            returnString += objectGetString(str7);
            returnString += objectGetString(str8);
            result = new DllResult(TestStatus.OK, $"returnString({returnString})");
            return result;
        }

        [Description("arrString = [string1, string2, ...")]
        public static DllResult String8ToArray(
            [Description("return array string")] ref string[] arrString,
            [Description("string 1")] object string1,
            [Description("string 2")] object string2,
            [Description("string 3")] object string3,
            [Description("string 4")] object string4,
            [Description("string 5")] object string5,
            [Description("string 6")] object string6,
            [Description("string 7")] object string7,
            [Description("string 8")] object string8,
            [Description("string 7")] object string9,
            [Description("string 8")] object string10)
        {
            DllResult result = new DllResult();
            List<string> list = new List<string>();

            string strTemp = objectGetString(string1);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);

            strTemp = objectGetString(string2);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string3);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string4);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string5);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string6);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string7);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);
            strTemp = objectGetString(string8);
            if (!string.IsNullOrEmpty(strTemp))
                list.Add(strTemp);

            arrString = list.ToArray();
            result.State = TestStatus.OK;
            return result;
        }

        [Description("String get value")]
        public static DllResult ArrayStringGetValueByIndex(
            [Description("array string")] string[] arrString,
            [Description("return value string")] ref string returnString,
            [Description("index")] int index)
        {
            DllResult result = new DllResult();
            returnString = "";
            if (arrString == null || arrString.Length == 0)
                return new DllResult("arrString is empty");
            if (index < 0)
                return new DllResult("index can't set less 0");
            if (index >= arrString.Length)
                return new DllResult($"index can't set over {arrString.Length}");

            returnString = arrString[index];

            result.State = string.IsNullOrEmpty(returnString) ? TestStatus.NG : TestStatus.OK;
            if (result.State == TestStatus.OK)
                result.NormalMsg = $"returnString({returnString}) = arrString[{index}]";
            else
                result.ErrMsg = $"arrString[{index}] is empty";
            return result;
        }

        [Description("String get value")]
        public static DllResult StringGetValue(
            [Description("return value string")] ref string returnString,
            [Description("original string")] string string1, 
            [Description("example: keyword= or keyword:")] string keyword)
        {
            DllResult result = new DllResult();
            returnString = "";
            if (string.IsNullOrEmpty(string1))
            {
                result.ErrMsg = "input parameter is empty";
                result.State = TestStatus.NG;
                return result; ;
            }
            if (string1.Contains(Environment.NewLine))
            {
                string[] arrStr = string1.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);

                if (!string.IsNullOrEmpty(keyword))
                {
                    foreach (var each in arrStr)
                    {
                        int idx = each.IndexOf(keyword);
                        if (idx < 0)
                            continue;
                        returnString = each.Substring(idx + keyword.Length, each.Length - idx - keyword.Length);
                        //break;
                    }
                }
                else
                {//rdkcheck bug?
                    int idx = arrStr[0].IndexOf(keyword);
                    if (idx >= 0)
                        returnString = arrStr[0].Substring(idx + keyword.Length, arrStr[0].Length - idx - keyword.Length);
                }
            }
            else
            {
                int idx = string1.IndexOf(keyword);
                if (idx >= 0)
                    returnString = string1.Substring(idx + keyword.Length, string1.Length - idx - keyword.Length);
            }

            result.State = string.IsNullOrEmpty(returnString) ? TestStatus.NG : TestStatus.OK;
            if (result.State == TestStatus.OK)
                result.NormalMsg = $"keyword({keyword}) = returnString({returnString})";
            else
                result.ErrMsg = $"Can't find keyword({keyword}) in inString({string1}) ";
            return result;
        }

        [Description("Usage scenarios: in string[] find keyword=[1, 2, 3], will return int[]=1,2,3")]
        public static DllResult ArrayStringGetValueByKey(
            [Description("return value")] ref object returnValue,
            [Description("original string")] string[] arrString,
            [Description("before sign of keyword")] string keyword,
            [Description("remove sign1: [ or { or (")] string removeSign1 = "[",
            [Description("remove sign2: ] or } or )")] string removeSign2 = "]",
            [Description("split sign: '=' or ',' or ';' or ':'")] char splitSign = ','
            )
        {
            DllResult result = new DllResult(TestStatus.NG);

            if (arrString == null || arrString.Length == 0)
            {
                result.ErrMsg = "'arrString' parameter is empty";
                result.State = TestStatus.NG;
                return result; ;
            }
            Type rtnType = returnValue.GetType();
            if (rtnType.IsArray)
            {
                Array array = (Array)returnValue;
                Array.Clear(array, 0, array.Length);
            }
            else if(rtnType.IsValueType)
            {
                returnValue = 0;
            }
            else if (rtnType.Equals(typeof(string)))
            {
                returnValue = "";
            }
            foreach (string str in arrString)
            {
                string afterTrim = str.Replace(removeSign1, "").Replace(removeSign2, "");//.Replace(" ", "");
                //string afterTrim = str.Trim(trimSign1, trimSign2);
                if (afterTrim.Contains(keyword))
                {
                    int idx = afterTrim.IndexOf(keyword);
                    afterTrim = afterTrim.Substring(idx + keyword.Length, afterTrim.Length - idx - keyword.Length);
                    afterTrim = afterTrim.Trim(' ');
                    if (afterTrim.Contains(splitSign))
                    {//rdkmodify 會產生額外class
                        returnValue = afterTrim.Split(splitSign).Select(s => int.TryParse(s, out int n) ? n : 0).ToArray();
                    }
                    else
                        returnValue = afterTrim;
                    result.NormalMsg = returnValue.ToString();
                    result.State = TestStatus.OK;
                    break;
                }
            }
            if (result.State == TestStatus.OK)
                result.NormalMsg = $"keyword:'{keyword}', returnValue:'{returnValue.ToString()}'";
            else
                result.ErrMsg = $"ArrayStringGetValues, Can't find '{keyword}'";
            return result;
        }

        [Description("ArrayStringGetValueByKeyandcompare: in string[] find keyword=[1, 2, 3], will return int[]=1,2,3")]
        public static DllResult ArrayStringGetValueByKeyandcompare(
        [Description("return value")] ref object returnValue,
        [Description("Min value")] object min,
        [Description("Max value")] object max,
        [Description("original string")] string[] arrString,
        [Description("before sign of keyword")] string keyword,
        [Description("remove sign1: [ or { or (")] string removeSign1 = "[",
        [Description("remove sign2: ] or } or )")] string removeSign2 = "]",
        [Description("split sign: '=' or ',' or ';' or ':'")] char splitSign = ','

    )
        {
            DllResult result = new DllResult(TestStatus.NG);
            if (min == null || min == System.DBNull.Value)
                return new DllResult("min == null");
            if (max == null || max == System.DBNull.Value)
                return new DllResult("max == null");

            if (arrString == null || arrString.Length == 0)
            {
                result.ErrMsg = "'arrString' parameter is empty";
                result.State = TestStatus.NG;
                return result; ;
            }
            Type rtnType = returnValue.GetType();
            if (rtnType.IsArray)
            {
                Array array = (Array)returnValue;
                Array.Clear(array, 0, array.Length);
            }
            else if (rtnType.IsValueType)
            {
                returnValue = 0;
            }
            else if (rtnType.Equals(typeof(string)))
            {
                returnValue = "";
            }
            foreach (string str in arrString)
            {
                string afterTrim = str.Replace(removeSign1, "").Replace(removeSign2, "").Replace(" ", "");
                //string afterTrim = str.Trim(trimSign1, trimSign2);
                if (afterTrim.Contains(keyword))
                {
                    int from_idx = afterTrim.IndexOf(keyword);
                    //int idx = afterTrim.IndexOf("=");
                    //afterTrim = afterTrim.Substring(idx, afterTrim.Length - idx);
                    if (afterTrim.Contains(splitSign))
                    {
                        int to_idx = afterTrim.IndexOf(splitSign);

                        string returnstring = afterTrim.Substring(from_idx, to_idx);
                        returnValue = afterTrim.Substring(to_idx + 1, afterTrim.Length - to_idx - 1);


                        result = VariableUtility.VarMinMaxCompare(min, returnValue, max);
                        if (result.State == TestStatus.NG)
                        {
                            result.ErrMsg = $"ArrayStringGetValueByKeyandcompare, " + result.ErrMsg;
                            break;
                            return result;
                        }
                            
                        //return result;
                        //result.NormalMsg = returnValue.ToString();
                        //result.State = TestStatus.OK;
                     
                    }

                }
            }
            //if (result.State == TestStatus.OK)
            //    result.NormalMsg = $"keyword:'{keyword}', returnValue:'{returnValue.ToString()}'";
            //else
            //    result.ErrMsg = $"ArrayStringGetValues, Can't find '{keyword}'";
            return result;
        }
        




    [Description("String to Dictionary object")]
        public static DllResult String2Dictionary(
            [Description("return value string")] ref object returnString,
            [Description("input string")] string inString)
        {
            DllResult result = new DllResult();
            returnString = "";
            if (string.IsNullOrEmpty(inString))
            {
                result.ErrMsg = "'inString' is empty";
                result.State = TestStatus.NG;
                return result; ;
            }
            if (inString.Contains(Environment.NewLine))
            {
                string[] arrStr = inString.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);
            }
            else
            {
                Dictionary<string, double[]> objIni = new Dictionary<string, double[]>();
                JsonFile.JsonToObject<Dictionary<string, double[]>>(inString, out objIni);

                Dictionary<string, double> objIni2 = new Dictionary<string, double>();
                JsonFile.JsonToObject<Dictionary<string, double>>(inString, out objIni2);
                List<byte> lstByte = new List<byte>();
                foreach (var key in objIni2)
                {
                    int dbData = Convert.ToInt16(key.Value * 1000);
                    byte upper = (byte)(dbData >> 8);
                    byte lower = (byte)(dbData & 0xff);
                    lstByte.Add(upper);
                    lstByte.Add(lower);
                }

                //System.IO.File.WriteAllBytes("D:\\test.bin", lstByte.ToArray());
                returnString = objIni;
                result.State = TestStatus.OK;
            }

            return result;
        }

        [Description("String split to array")]
        public static DllResult String2Array(
            [Description("return value string")] ref string[] rtnStringArray,
             [Description("split sign: '=' or ',' or ';' or ':'")] char splitSign = ',',
            [Description("input string")] string inString = "")
        {
            DllResult result = new DllResult();
            if (string.IsNullOrEmpty(inString))
            {
                return new DllResult("'inString' is empty");
            }
            //rdkmodify add splitSign check
            List<string> lstString = new List<string>();
            if (inString.Contains(Environment.NewLine))
            {
                string[] arrStr = inString.Split(new string[] { Environment.NewLine }, StringSplitOptions.None);
                
                foreach(var each in arrStr)
                {
                    lstString.AddRange(each.Split(splitSign));
                }
            }
            else
            {
                lstString.AddRange(inString.Split(splitSign));
            }
            rtnStringArray = lstString.ToArray();
            result.State = TestStatus.OK;
            return result;
        }

        [Description("returnString = setString")]
        public static DllResult JsonDictionaryGetValue(
            [Description("return value")] ref object rtnValue,
            [Description("json string of Dictionary")] string jsonDict,
            [Description("key")] string key = "")
        {
            DllResult rtnResult = new DllResult(TestStatus.NG);

            key = key.Trim();
            Dictionary<string, string> dict = new Dictionary<string, string>();
            rtnResult = ArrayObjectUtility.Json2Dictionary(jsonDict, ref dict);
            if (((Dictionary<string, string>)dict).TryGetValue(key, out string dictValue))
            {
                rtnResult = new DllResult(TestStatus.OK, $"key({key}), value({dictValue})");
                rtnValue = dictValue;
            }
            else
                rtnResult = new DllResult($"key({key}) get value error");

            return rtnResult;
        }

        //rdkmodify splitSign to replace Sign
        [Description("outVar = hexString.ToString()\r\n" +
            "hexString: 50304b3030343434ffffffff\r\n" +
            "outString: P0K00444")]
        public static DllResult HexString2String(
            ref string outString,
            string hexString,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result;
            if (string.IsNullOrEmpty(hexString))
                return new DllResult("hexString is empty");

            hexString = hexString.ToLower();

            if (!string.IsNullOrEmpty(splitSign))
            {
                hexString = hexString.Replace(splitSign, "");
            }
            if (hexString.Contains(" "))
                hexString = hexString.Replace(" ", "");

            int count = hexString.Length / 2;
            List<byte> rawBytes = new List<byte>();
            for (int i = 0; i < count; i++)
            {
                byte tempByte = Convert.ToByte(hexString.Substring(i * 2, 2), 16);
                if (tempByte != 0 && tempByte != 0xff)
                    rawBytes.Add(tempByte);
            }
            outString = Encoding.ASCII.GetString(rawBytes.ToArray());

            return new DllResult(TestStatus.OK, $"outString({outString})"); ;
        }

        [Description("outVar = hexString.ToInt()\r\ninput example: 0x40 0x7c\\r\\n")]
        private static DllResult HexString2ToInt(
            ref int outVar,
            string hexString,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result;
            if (string.IsNullOrEmpty(hexString))
                return new DllResult("strIn is empty");

            hexString = hexString.ToLower();
            hexString = hexString.Trim().Replace("0x", "");
            hexString = hexString.Replace(splitSign, "");
            if (int.TryParse(hexString, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out outVar))
                result = new DllResult(TestStatus.OK, $"hex({hexString}) => outVar({outVar})");
            else
                result = new DllResult($"hex({hexString}) => outVar({outVar})");

            return result;
        }

        [Description("For parsing iperf3 return content")]
        public static DllResult Iperf3ParsingContent(string[] content, double maxSpeed, double minSpeed, string keyword = "sec")
        {
            if (content == null || content.Length == 0)
                return new DllResult("Iperf3ParsingContent-content is empty");
            
            DllResult result = new DllResult("Iperf3ParsingContent-Parsing error");

            string strDone = content[content.Length - 1];
            if (!strDone.Contains("Done"))
                return new DllResult("Iperf3ParsingContent-not contain 'Done'");
            
            double netSpeed = -1;
            
            for (int idx = content.Length - 1; idx > 0; idx--)
            {   //"[SUM]   0.00-10.01  sec   920 MBytes   771 Mbits/sec                  receiver"
                if (content[idx].Contains("receiver"))
                {
                    string[] arrString = content[idx].Split(new[] { "  " }, StringSplitOptions.None).Select(a => a).Where(b => !string.IsNullOrEmpty(b)).ToArray();
                    for (int idy = arrString.Length - 1; idy > 0; idy--)
                    {
                        if (arrString[idy].Contains(keyword))
                        {
                            string[] arrString2 = arrString[idy].Trim().Split(' ');
                            if (arrString2.Length > 0)
                            {
                                if (double.TryParse(arrString2[0], out netSpeed))
                                {
                                    if (netSpeed >= minSpeed && netSpeed <= maxSpeed)
                                        result = new DllResult(TestStatus.OK, $"*#NetSpeed({netSpeed}), *#Min({minSpeed}) <= ({netSpeed}) <= *#Max({maxSpeed})");
                                    else
                                        result.ErrMsg = $"*#NetSpeed({netSpeed}), *#Min({minSpeed}) <= ({netSpeed}) <= *#Max({maxSpeed})";
                                    break;
                                }
                            }
                        }
                    }
                    if (netSpeed != -1)
                        break;
                }
            }
            return result;
        }
    }
}
