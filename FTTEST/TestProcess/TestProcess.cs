using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using NEAT_HARRIS_AUDIO.SDriver;
using NEAT_HARRIS_AUDIO.UDFs;
using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.Database;
using System.Data.OleDb;
using System.Windows.Forms;

namespace NEAT_HARRIS_AUDIO.TestProcess
{
    class TestProcess
    {
    }
}
namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
        bool PRE_MainTestProcess()
        {
            //检查料号
            savelogs( "[" + DateTime.Now + "]" + textBoxSn.Text );

            //if (DIXIE_TEST() == false) return false;
            return true;
        }

        bool FUD_MainTestProcess()
        {
            if (SDriverX.g_modelInfo.sSn.Substring(0, 2).ToUpper() == "NA")
            {
                if (FUD_Arran() == false) return false;
            }
            else if (SDriverX.g_modelInfo.sSn.Substring(0, 2).ToUpper() == "NB")
            {
                if (FUD_Barra() == false) return false;
            }
            else if (SDriverX.g_modelInfo.sSn.Substring(0, 2).ToUpper() == "NC")
            {
                if (FUD_Cardhu() == false) return false;
            }
            else
            {
                SetMsg("当前料号信息未维护", UDFs.UDF.COLOR.FAIL);
                return false;
            }

            // 上传 Oracle
            if (Oracle.UpdateServer("insert into rknmgr.progdata (trid,line_code,prog_info,prog_sta,okng) values ('" + SDriverX.g_modelInfo.sSn + "','" + GlobalConfig.sMesEid.Substring(5, 3) + "','times:" + g_iTimerCycle.ToString() + "','FUD', 'OK')") == false)
            {
                SetMsg("上传测试记录失败", UDF.COLOR.FAIL);
                return false;
            } 

            int retrytime = 0;
            isrt:
            DateTime dt1 = DateTime.Now;
            SetMsg("保存分位开始"+ FW_TEMP, UDF.COLOR.WORK);
            //if (FW_TEMP=="")
            //{
            //    MessageBox.Show("分位为空");
            //    return;
            //}            

            OleDbDataReader reader;
            string sql = "select FW_DATA from RKNMGR.Insp_Xiaomi_Fw where  SSN='" + SDriverX.g_modelInfo.sSn + "'  order by SYSDAT DESC";
            if (Oracle.ServerExecute(sql, out reader) == false)
            {
                retrytime++;
                if (retrytime < 6)
                {
                    goto isrt;
                }
                SetMsg("数据库err", UDF.COLOR.FAIL);
                //MessageBox.Show("没有读到存储分位");                    
                return false ;
            }
            else
            {
                if (reader.HasRows)
                {
                    //string m = "";
                    //while (reader.Read())
                    //{
                    //      m = reader["FW_DATA"].ToString();
                    //}
                    
                    //if (m=="OK")
                    //{
                        //sql = ("insert RKNMGR.Insp_Xiaomi_Fw(SSN,MODEL,WORKORDER,FW_DATA,SYSDAT,REMARK) values ('" + SDriverX.g_modelInfo.sSn + "','" + SDriverX.g_modelInfo.sPart_no + "','" + SDriver.SDriverX.g_modelInfo.sWord + " ','" + FW_TEMP + "', to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss'), 'OK')");
                        sql = "update RKNMGR.Insp_Xiaomi_Fw set FW_DATA='"+ FW_TEMP + "'where SSN='"+ SDriverX.g_modelInfo.sSn + "'";
                        if (Oracle.UpdateServer(sql) == false)
                        {
                            retrytime++;
                            if (retrytime < 6)
                            {
                                goto isrt;
                            }
                            SetMsg("数据库更新分位失败", UDF.COLOR.FAIL);
                            MessageBox.Show("数据库更新分位失败");
                            return false;
                        }
                    //}
                    
                }
                else
                {
                    sql = "insert into RKNMGR.Insp_Xiaomi_Fw(SSN,MODEL,WORKORDER,FW_DATA,SYSDAT,REMARK) values ('" + SDriverX.g_modelInfo.sSn + "','" + SDriverX.g_modelInfo.sPart_no + "','" + SDriver.SDriverX.g_modelInfo.sWord + " ','" + FW_TEMP + "', to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss'), 'OK')";
                    if (Oracle.UpdateServer(sql) == false)
                    {
                        retrytime++;
                        if (retrytime < 6)
                        {
                            goto isrt;
                        }
                        SetMsg("数据库插入分位失败", UDF.COLOR.FAIL);
                        MessageBox.Show("数据库插入分位失败");
                        return false;
                    }
                }

            }
            SetMsg("fw — save —ok", UDF.COLOR.WORK);
            return true;
        }
        bool FTA_MainTestProcess()
        {
            //检查料号
            //AXXUSNFB----.NBARB11
            if (SDriverX.g_modelInfo.sPart_no.Substring(9, 3).ToUpper() == "AO1")
            {
                if (FTA_Cardhu() == false) return false;
            }


            return true;
        }
    }
}
