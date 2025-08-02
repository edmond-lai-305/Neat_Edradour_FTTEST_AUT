using CommonUtility;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics.Eventing.Reader;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static System.Net.WebRequestMethods;
using File = System.IO.File;
using CommonDefine;
using System.Xml.Linq;
using System.Data.SqlTypes;
using System.Security.Permissions;

namespace AvtcExFunc
{
    public class CCMTesterUtility
    {
        public static DllResult Parsing_CCMTester_Result(
           [Description("return string")] ref string rtnContent,
           [Description("file Path 1")] object filePath1,
           [Description("file Path 2")] object filePath2,
           [Description("file Path 3")] object filePath3,
           [Description("file Path 4")] object filePath4,
           [Description("file Path 5")] object filePath5,
           [Description("Pass keyword")] string passKeyword = "Pass",
           [Description("keyweord 1")] string keyeord1 = "",
           [Description("keyweord 2")] string keyeord2 = "",
           [Description("keyweord 3")] string keyeord3 = "",
           [Description("keyweord 4")] string keyeord4 = "",
           [Description("keyweord 5")] string keyeord5 = "")
        {//
            DllResult result = new DllResult(TestStatus.NG);

            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (!File.Exists(filePath))
                return new DllResult($"File not exist ({filePath})");

            string[] content = File.ReadAllLines(filePath);
            if (content == null || ((string[])content).Length == 0)
            {
                return new DllResult($"read file({filePath}) is emtpy");
            }

            foreach (string line in content)
            {
                if (!string.IsNullOrEmpty(keyeord1) && line.Contains(keyeord1))
                {
                    if (!string.IsNullOrEmpty(passKeyword) && line.Contains(passKeyword))
                        result.State = TestStatus.OK;
                    result.NormalMsg += line + ", ";
                }
                if (!string.IsNullOrEmpty(keyeord2) && line.Contains(keyeord2))
                {
                    if (!string.IsNullOrEmpty(passKeyword) && line.Contains(passKeyword))
                        result.State = TestStatus.OK;
                    result.NormalMsg += line + ", ";
                }
                if (!string.IsNullOrEmpty(keyeord3) && line.Contains(keyeord3))
                {
                    if (!string.IsNullOrEmpty(passKeyword) && line.Contains(passKeyword))
                        result.State = TestStatus.OK;
                    result.NormalMsg += line + ", ";
                }
                if (!string.IsNullOrEmpty(keyeord4) && line.Contains(keyeord4))
                {
                    if (!string.IsNullOrEmpty(passKeyword) && line.Contains(passKeyword))
                        result.State = TestStatus.OK;
                    result.NormalMsg += line + ", ";
                }
                if (!string.IsNullOrEmpty(keyeord5) && line.Contains(keyeord5))
                {
                    if (!string.IsNullOrEmpty(passKeyword) && line.Contains(passKeyword))
                        result.State = TestStatus.OK;
                    result.NormalMsg += line + ", ";
                }
            }
            result.NormalMsg = result.NormalMsg.Remove(result.NormalMsg.Length - 2, 2);
            rtnContent = result.NormalMsg;
            if (result.State == TestStatus.NG)
            {
                if (string.IsNullOrEmpty(passKeyword))
                    result.State = TestStatus.OK;
                else
                {
                    result.ErrMsg = result.NormalMsg;
                    result.NormalMsg = "";
                }
            }
            return result;
        }

        public static DllResult Parsing_White_Result(
           [Description("file Path 1")] string filePath1,
           [Description("file Path 2")] string filePath2,
           [Description("file Path 3")] string filePath3,
           [Description("file Path 4")] string filePath4,
           [Description("file Path 5")] string filePath5,
           [Description("Create new List path or not")] bool isCreateNew = false)
        {//
            DllResult result = new DllResult(TestStatus.NG);

            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (!File.Exists(filePath))
                return new DllResult($"File not exist ({filePath})");

            string[] content = File.ReadAllLines(filePath);
            if (content == null || ((string[])content).Length == 0)
            {
                return new DllResult($"read file({filePath}) is emtpy");
            }

            foreach (string line in content)
            {
                if (line.Contains("White chart result:"))
                {
                    if (line.Contains("Pass"))
                        result.State = TestStatus.OK;
                    result.NormalMsg = line;
                }
            }

            if (result.State == TestStatus.NG)
            {
                result.ErrMsg = result.NormalMsg;
                result.NormalMsg = "";
            }
            return result;
        }

        [AvtcMethodDefAttribute("Check SFR value", true)]
        public static DllResult CheckToFCV_SFR(
           [Description("file Path 1")] string filePath1,
           [Description("file Path 2")] string filePath2,
           [Description("file Path 3")] string filePath3,
           [Description("file Path 4")] string filePath4,
           [Description("file Path 5")] string filePath5)
        {//
            DllResult result = new DllResult(TestStatus.NG);

            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (!File.Exists(filePath))
                return new DllResult($"File not exist ({filePath})");

            string[] content = File.ReadAllLines(filePath);
            if (content == null || ((string[])content).Length == 0)
            {
                return new DllResult($"read file({filePath}) is emtpy");
            }

            string[] title = content[0].Split(',');
            for (int idx = 1; idx < content.Length; idx++)
            {
                string[] arrLine = content[idx].Split(',');
                if (arrLine.Length >= 8)
                {
                    string name = Path.GetFileNameWithoutExtension(arrLine[0]) + "_";
                    result.CellResults.Add(new ResultValueClass(name + title[2], arrLine[2], arrLine[1], arrLine[3]));
                    //result.CellResults[result.CellResults.Count - 1].OkNg = TestStatus.OK;
                    result.CellResults.Add(new ResultValueClass(name + title[6], arrLine[6], arrLine[5], arrLine[7]));
                    //result.CellResults[result.CellResults.Count - 1].OkNg = TestStatus.OK;
                }
            }

            result.State = result.CellResults.All(a => a.OkNg == TestStatus.OK) ? (TestStatus.OK) : TestStatus.NG;
            if (result.State == TestStatus.OK)
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            else
                result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);
            return result;
        }

        public static DllResult SaveCCMtesttoSummay(
           [Description("file Path 1")] string filePath1,
           [Description("file Path 2")] string filePath2,
           [Description("file Path 3")] string filePath3,
           [Description("file Path 4")] string filePath4,
           [Description("file Path 5")] string filePath5,
           [Description("file Path 5")] string ItemList, 
           string ItemList_rename,
           string ignore_list
           
           )
        {//
            DllResult result = new DllResult(TestStatus.NG);

            string filePath = StringUtility.objectGetString(filePath1);
            filePath += StringUtility.objectGetString(filePath2);
            filePath += StringUtility.objectGetString(filePath3);
            filePath += StringUtility.objectGetString(filePath4);
            filePath += StringUtility.objectGetString(filePath5);

            if (!File.Exists(filePath))
                return new DllResult($"File not exist ({filePath})");

            string[] content = File.ReadAllLines(filePath);
            if (content == null || ((string[])content).Length == 0)
            {
                return new DllResult($"read file({filePath}) is emtpy");
            }

            string[] title = content[0].Split(',');
            string[] item = ItemList.Split(',');
            string[] item_rename = ItemList.Split(',');
            string[] item_ignore = ignore_list.Split(',');
            for (int idx = 1; idx < content.Length; idx++)
            {
                string[] arrLine = content[idx].Split(',');
                for(int i = 0; i<item.Length; i++)
                {
                   for(int j = 0;j< title.Length; j++)
                   {
                        
                        for (int k = 0; k< item_ignore.Length; k++)
                        {
                            if(arrLine[j].Trim() == item_ignore[k].Trim())
                            {                               
                                goto next;
                            }
                        }
                        if (item[i].Trim()== title[j].Trim())
                        {                         
                            result.CellResults.Add(new ResultValueClass(item_rename[i], arrLine[j]));
                        }
                    next:;
                        
                    }
                }             
            }

            result.State = result.CellResults.All(a => a.OkNg == TestStatus.OK) ? (TestStatus.OK) : TestStatus.NG;
            if (result.State == TestStatus.OK)
                result.NormalMsg = JsonFile.ObjectToJsonString(result.CellResults);
            else
                result.ErrMsg = JsonFile.ObjectToJsonString(result.CellResults);
            return result;
        }
    }

    
    


}
