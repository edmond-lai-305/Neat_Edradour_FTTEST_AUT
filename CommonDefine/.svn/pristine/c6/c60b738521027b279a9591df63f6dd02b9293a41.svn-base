using Newtonsoft.Json;
using Newtonsoft.Json.Converters;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.ConstrainedExecution;
using System.Runtime.InteropServices.ComTypes;
using System.Security.Cryptography;
using static System.Runtime.CompilerServices.RuntimeHelpers;

namespace CommonDefine
{
    [Serializable]
    public class ResultValueClass
    {
        public string Name = "";
        public string ReName = "";
        public string Value = "";
        public string MaxLimit = "";
        public string MinLimit = "";
        public string ErrCode = "";
        [JsonConverter(typeof(StringEnumConverter))]
        public TestStatus OkNg = TestStatus.NG;
        public ResultValueClass()
        {
        }
        public ResultValueClass(string name, string value)
        {
            Name = name.Trim();
            Value = value.Trim();
            OkNg = TestStatus.OK;
        }
        public ResultValueClass(string name, string value, string minLmt, string maxLmt)
        {
            Name = name.Trim();
            Value = value.Trim();
            MaxLimit = maxLmt;
            MinLimit = minLmt;
            OkNg = TestStatus.NG;

            if (!double.TryParse(minLmt, out double dbmin))
                return;

            if (!double.TryParse(value, out double dbVar))
                return;

            if (!double.TryParse(maxLmt, out double dbmax))
                return;

            if (dbmin <= dbVar && dbVar <= dbmax)
                OkNg = TestStatus.OK;
            else if (dbmin == dbmax)
                OkNg = TestStatus.OK;
        }

        public ResultValueClass(string name, double dbVar, double dbmin, double dbmax)
        {
            Name = name;
            Value = dbVar.ToString();
            MaxLimit = dbmax.ToString();
            MinLimit = dbmin.ToString();
            OkNg = TestStatus.NG;

            if (dbVar >= dbmin && dbVar <= dbmax)
                OkNg = TestStatus.OK;
            else if (dbmin == dbmax)
                OkNg = TestStatus.OK;
        }
        public ResultValueClass(string name, double dbVar,
            VariableComparison minCompare, double dbmin,
            VariableComparison maxCompare, double dbmax)
        {
            Name = name;
            Value = dbVar.ToString();
            MaxLimit = dbmax.ToString();
            MinLimit = dbmin.ToString();
            OkNg = TestStatus.NG;

            int matchCnt = 0;
            switch (minCompare)
            {
                case VariableComparison.Over:
                    matchCnt += (dbVar > dbmin)? 1 : 0 ;
                    break;

                case VariableComparison.OverEqual:
                    matchCnt += (dbVar >= dbmin) ? 1 : 0;
                    break;

                case VariableComparison.Equal:
                    matchCnt += (dbVar == dbmin) ? 1 : 0;
                    break;

                case VariableComparison.NotEqual:
                    matchCnt += (dbVar != dbmin) ? 1 : 0;
                    break;

                case VariableComparison.NoCheck:
                    matchCnt += 1;
                    break;

                default:
                    break;
            }

            switch (maxCompare)
            {
                case VariableComparison.Less:
                    matchCnt += (dbVar < dbmax) ? 1 : 0;
                    break;

                case VariableComparison.LessEqual:
                    matchCnt += (dbVar <= dbmax) ? 1 : 0;
                    break;

                case VariableComparison.Equal:
                    matchCnt += (dbVar == dbmax) ? 1 : 0;
                    break;

                case VariableComparison.NotEqual:
                    matchCnt += (dbVar != dbmax) ? 1 : 0;
                    break;

                case VariableComparison.NoCheck:
                    matchCnt += 1;
                    break;

                default:
                    break;
            }
            if (dbmin == dbmax)
                matchCnt = 2;
            if (matchCnt == 2)
                OkNg = TestStatus.OK;
        }
    }

    [Serializable]
    public enum ResultStoreMethod
    {
        NoStore = 0,
        StoreValue = 1,
        CheckMaxMin = 2,
        CustomStore = 3,
    }
}
