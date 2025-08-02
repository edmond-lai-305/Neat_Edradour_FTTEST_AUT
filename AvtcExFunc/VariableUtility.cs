using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Security.AccessControl;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using CommonDefine;

namespace AvtcExFunc
{
    public class VariableUtility
    {
        [Description("outVar = var1 + var2\r\nif (outVar > compareVar) state=OK")]
        public static DllResult VariableOperateThenCheck(
            ref object outVar,
            object var1,
            VariableOperation varOperate,
            object var2,
            VariableComparison compareOperate,
            object compareVar)
        {
            DllResult result = new DllResult("");
            result = VariableOperate(ref outVar, var1, varOperate, var2);
            if (result.State != TestStatus.OK)
                return result;

            DllResult result2 = VariableCompare(outVar, compareOperate, compareVar);
            result.State = result2.State;
            if (!string.IsNullOrEmpty(result2.NormalMsg))
                result.NormalMsg += ", " + result2.NormalMsg;

            if (!string.IsNullOrEmpty(result2.ErrMsg))
                result.ErrMsg += ", " + result2.ErrMsg;
            return result;
        }

        [Description("outVar = var1 + var2")]
        public static DllResult VariableOperate(
            ref object outVar, 
            object var1, 
            VariableOperation varOperate, 
            object var2)
        {
            if (var1 == null || var1 == System.DBNull.Value)
                return new DllResult("var1 == null");

            if (var2 == null || var2 == System.DBNull.Value)
                return new DllResult("var2 == null");

            if (!double.TryParse(var1.ToString(), out double db1))
                return new DllResult("var1 can't convert to double");

            if (!double.TryParse(var2.ToString(), out double db2))
                return new DllResult("var2 can't convert to double");
            Type outType = outVar.GetType();

            if (!outType.IsValueType)
                return new DllResult("outVar is not value type");
            double dbOut = 0;
            DllResult result = new DllResult("");
            switch (varOperate)
            {
                case VariableOperation.Plus:
                    result.NormalMsg = $"outVar={db1}+{db2}";
                    dbOut = db1 + db2;
                    break;

                case VariableOperation.Minus:
                    result.NormalMsg = $"outVar={db1}-{db2}";
                    dbOut = db1 - db2;
                    break;

                case VariableOperation.Multiply:
                    result.NormalMsg = $"outVar={db1}*{db2}";
                    dbOut = db1 * db2;
                    break;

                case VariableOperation.Divide:
                    result.NormalMsg = $"outVar={db1}/{db2}";
                    dbOut = db1 / db2;
                    break;

                case VariableOperation.Remainder:
                    result.NormalMsg = $"outVar={db1}%{db2}";
                    dbOut = db1 % db2;
                    break;

                case VariableOperation.Power:
                    result.NormalMsg = $"outVar={db1}^{db2}";
                    dbOut = Math.Pow(db1, db2);
                    break;

                case VariableOperation.And:
                    result.NormalMsg = $"outVar={db1}&{db2}";
                    dbOut = ((int)db1 & (int)db2);
                    break;

                case VariableOperation.Or:
                    result.NormalMsg = $"outVar={db1}|{db2}";
                    dbOut = ((int)db1 | (int)db2);
                    break;

                case VariableOperation.Xor:
                    result.NormalMsg = $"outVar={db1}⊕{db2}";
                    dbOut = ((int)db1 ^ (int)db2);
                    break;

                case VariableOperation.AbsPlus:
                    result.NormalMsg = $"outVar=|{db1}+{db2}|";
                    dbOut = Math.Abs(db1 + db2);
                    break;

                case VariableOperation.AbsMinus:
                    result.NormalMsg = $"outVar=|{db1}-{db2}|";
                    dbOut = Math.Abs(db1 - db2);
                    break;

                case VariableOperation.AbsMultiply:
                    result.NormalMsg = $"outVar=|{db1}*{db2}|";
                    dbOut = Math.Abs(db1 * db2);
                    break;

                case VariableOperation.AbsDivide:
                    result.NormalMsg = $"outVar=|{db1}/{db2}|";
                    dbOut = Math.Abs(db1 / db2);
                    break;
            }

            if (outType.Equals(typeof(int)))
            {
                outVar = ((int)dbOut);
            }
            else if (outType.Equals(typeof(byte)))
            {
                outVar = ((byte)dbOut);
            }
            else if (outType.Equals(typeof(char)))
            {
                outVar = ((char)dbOut);
            }
            else if (outType.Equals(typeof(double)))
            {
                outVar = dbOut;
            }
            result.State = TestStatus.OK;

            return result;
        }

        //[Description("byte compare")]
        //public static DllResult ByteCompare(byte var1 = 0, VariableComparison varOperate = VariableComparison.Equal, byte var2 = 0)
        //{
        //    DllResult result = new DllResult();
        //    result.ErrMsg = "";

        //    switch (varOperate)
        //    {
        //        case VariableComparison.Equal:
        //            result.State = (var1 == var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.NotEqual:
        //            result.State = (var1 != var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.OverEqual:
        //            result.State = (var1 >= var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.LessEqual:
        //            result.State = (var1 <= var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.Over:
        //            result.State = (var1 > var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.Less:
        //            result.State = (var1 < var2) ? TestStatus.OK : TestStatus.NG;
        //            break;
        //    }

        //    return result;
        //}

        //[Description("int compare")]
        //public static DllResult IntCompare(int var1 = 0, VariableComparison varOperate = VariableComparison.Equal, int var2 = 0)
        //{
        //    DllResult result = new DllResult();
        //    result.ErrMsg = "";

        //    switch (varOperate)
        //    {
        //        case VariableComparison.Equal:
        //            result.State = (var1 == var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.NotEqual:
        //            result.State = (var1 != var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.OverEqual:
        //            result.State = (var1 >= var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.LessEqual:
        //            result.State = (var1 <= var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.Over:
        //            result.State = (var1 > var2) ? TestStatus.OK : TestStatus.NG;
        //            break;

        //        case VariableComparison.Less:
        //            result.State = (var1 < var2) ? TestStatus.OK : TestStatus.NG;
        //            break;
        //    }

        //    return result;
        //}

        [Description("Variable compare\r\nexample: var1 < var2")]
        public static DllResult VariableCompare(
            object var1,
            VariableComparison compareOperate,
            object var2)
        {
            if (var1 == null || var1 == System.DBNull.Value)
                return new DllResult("var1 == null");

            if (var2 == null || var2 == System.DBNull.Value)
                return new DllResult("var2 == null");

            if (!double.TryParse(var1.ToString(), out double db1))
                return new DllResult("var1 can't convert to double");

            if (!double.TryParse(var2.ToString(), out double db2))
                return new DllResult("var2 can't convert to double");

            DllResult result = new DllResult("");
            switch (compareOperate)
            {
                case VariableComparison.Less:
                    if (db1 < db2)
                    {
                        result.NormalMsg += $"{db1} < var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} < var2({db2})";
                    break;

                case VariableComparison.LessEqual:
                    if (db1 <= db2)
                    {
                        result.NormalMsg += $"{db1} <= var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} <= var2({db2})";
                    break;

                case VariableComparison.Over:
                    if (db1 > db2)
                    {
                        result.NormalMsg += $"{db1} > var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} > var2({db2})";
                    break;

                case VariableComparison.OverEqual:
                    if (db1 >= db2)
                    {
                        result.NormalMsg += $"{db1} >= var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} >= var2({db2})";
                    break;

                case VariableComparison.Equal:
                    if (db1 == db2)
                    {
                        result.NormalMsg += $"{db1} == var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} == var2({db2})";
                    break;

                case VariableComparison.NotEqual:
                    if (db1 != db2)
                    {
                        result.NormalMsg += $"{db1} != var2({db2})";
                        result.State = TestStatus.OK;
                    }
                    else
                        result.ErrMsg = $"{db1} != var2({db2})";
                    break;
            }
            return result;
        }

        [Description("Variable compare\r\nexample: min <= varIn >= max")]
        public static DllResult VarMinMaxCompare(
            object min,
            object varIn,
            object max)
        {
            if (min == null || min == System.DBNull.Value)
                return new DllResult("min == null");

            if (varIn == null || varIn == System.DBNull.Value)
                return new DllResult("varIn == null");

            if (max == null || max == System.DBNull.Value)
                return new DllResult("max == null");

            if (!double.TryParse(min.ToString(), out double dbmin))
                return new DllResult("min can't convert to double");

            if (!double.TryParse(varIn.ToString(), out double dbVar))
                return new DllResult("varIn can't convert to double");

            if (!double.TryParse(max.ToString(), out double dbmax))
                return new DllResult("max can't convert to double");

            DllResult result;
            if (dbmin <= dbVar && dbVar <= dbmax)
                result = new DllResult(TestStatus.OK, $"min({dbmin}) <= {dbVar} <= max({dbmax})");
            else
                result = new DllResult($"min({dbmin}) <= {dbVar} <= max({dbmax})");
            return result;
        }

        [Description("Check array variable is empty\r\n")]
        public static DllResult CheckArrayElementIsZero(
            double[] arrVar,
            [Description("Out status array = zero")] TestStatus emptyOutStates = TestStatus.OK)
        {
            if (arrVar == null || arrVar.Length == 0)
                return new DllResult("arrVar == null");

            int idx = 0, matchCnt = 0;
            for (; idx < arrVar.Length; idx++)
            {
                if (arrVar[idx] == 0)
                    matchCnt++;
            }
            DllResult rtn = new DllResult();
            if (emptyOutStates == TestStatus.OK)
                rtn.State = (matchCnt == arrVar.Length) ? TestStatus.NG : TestStatus.OK;
            else
                rtn.State = (matchCnt == arrVar.Length) ? TestStatus.OK : TestStatus.NG;
            if (rtn.State == TestStatus.OK)
                rtn.NormalMsg = "array is empty";
            else
                rtn.ErrMsg = "array is empty";
            return rtn;
        }

        [Description("Check array variable is empty\r\n")]
        public static DllResult AddArrayValue(
            ref List<string> arrVar,
            [Description("var1")] object var1,
            [Description("var2")] object var2,
            [Description("var3")] object var3,
            [Description("var4")] object var4,
            [Description("var5")] object var5,
            [Description("var6")] object var6,
            [Description("var7")] object var7,
            [Description("var8")] object var8,
            [Description("var9")] object var9,
            [Description("var10")] object var10,
            [Description("Out status array = zero")] bool isCreateNew = false)
        {
            DllResult rtn = new DllResult(TestStatus.NG);
            if (arrVar == null || isCreateNew)
                arrVar = new List<string>() ;

            string strTemp = StringUtility.objectGetString(var1);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var2);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var3);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var4);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var5);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var6);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var7);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var8);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var9);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            strTemp = StringUtility.objectGetString(var10);
            if (!string.IsNullOrEmpty(strTemp))
                arrVar.Add(strTemp);

            if (arrVar.Count > 0)
                rtn = new DllResult(TestStatus.OK,$"arrVar Length({arrVar.Count})");
            else
                rtn.ErrMsg = "array is empty";
            return rtn;
        }

        //[Description("double compare")]
        //public static DllResult DoubleCompare(
        //    double var1 = 0, 
        //    VariableComparison compareOperate = VariableComparison.Equal, 
        //    double var2 = 0)
        //{
        //    DllResult result = new DllResult("");

        //    switch (compareOperate)
        //    {
        //        case VariableComparison.Less:
        //            if (var1 < var2)
        //            {
        //                result.NormalMsg += $"{var1} < {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} < {var2}";
        //            break;

        //        case VariableComparison.LessEqual:
        //            if (var1 <= var2)
        //            {
        //                result.NormalMsg += $"{var1} <= {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} <= {var2}";
        //            break;

        //        case VariableComparison.Over:
        //            if (var1 > var2)
        //            {
        //                result.NormalMsg += $"{var1} > {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} > {var2}";
        //            break;

        //        case VariableComparison.OverEqual:
        //            if (var1 >= var2)
        //            {
        //                result.NormalMsg += $"{var1} >= {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} >= {var2}";
        //            break;

        //        case VariableComparison.Equal:
        //            if (var1 == var2)
        //            {
        //                result.NormalMsg += $"{var1} == {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} == {var2}";
        //            break;

        //        case VariableComparison.NotEqual:
        //            if (var1 != var2)
        //            {
        //                result.NormalMsg += $"{var1} != {var2}";
        //                result.State = TestStatus.OK;
        //            }
        //            else
        //                result.ErrMsg = $"{var1} != {var2}";
        //            break;
        //    }
        //    return result;
        //}
        [Description("outVar = strIn.ToInt()\r\ninput example: 0x40 0x7c\\r\\n")]
        public static DllResult IntToHex(
            int inVar,
            ref string strHex,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result = new DllResult(TestStatus.OK);
            strHex = inVar.ToString("X4");
            //strHex = Regex.Replace(inVar.ToString("X4"), "..", "0x$0"+ splitSign).TrimEnd();
            strHex = string.Format("0x{0:x2}{1:}0x{2:x2}", (inVar & 0xff00) >> 8, splitSign, inVar & 0xff);
            return result;
        }

        [Description("outVar = strIn.ToInt()\r\ninput example: 0x40 0x7c\\r\\n")]
        public static DllResult UintToHex(
            uint inVar,
            ref string strHex,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result = new DllResult(TestStatus.OK);
            //inVar = 2941052054;
            //strHex = "AF4CE496" => 0xAF 0x4C 0xE4 0x96
            string strTemp = inVar.ToString("X");
            strHex = "";
            for (int idx = 0; idx < strTemp.Length - 1; idx += 2)
            {
                strHex += "0x" + strTemp.Substring(idx, 2) + splitSign;
            }
            return result;
        }

        [Description("outVar = strIn.ToInt()\r\ninput example: 0x40 0x7c\\r\\n")]
        public static DllResult Hex2ToInt(
            string strIn,
            ref int outVar,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result;
            if (string.IsNullOrEmpty(strIn))
                return new DllResult("strIn is empty");

            strIn = strIn.ToLower();
            strIn = strIn.Trim().Replace("0x", "");
            strIn = strIn.Replace(splitSign, "");
            if (int.TryParse(strIn, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out outVar))
                result = new DllResult(TestStatus.OK, $"{strIn} => {outVar}");
            else
                result = new DllResult($"{strIn} => {outVar}");

            return result;
        }

        [Description("hex string to int")]
        public static DllResult HexStringToNumber(
            string strIn,
            ref int outVar,
            [Description("split sign: ' ' or ',' or ';'")] string splitSign = " "
            )
        {
            DllResult result;
            if (string.IsNullOrEmpty(strIn))
                return new DllResult("strIn is empty");

            strIn = strIn.ToLower();
            strIn = strIn.Trim().Replace("0x", "");
            strIn = strIn.Replace(splitSign, "");
            if (int.TryParse(strIn, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out outVar))
                result = new DllResult(TestStatus.OK, $"{strIn} => {outVar}");
            else
                result = new DllResult($"{strIn} => {outVar}");

            return result;
        }
    }
}
