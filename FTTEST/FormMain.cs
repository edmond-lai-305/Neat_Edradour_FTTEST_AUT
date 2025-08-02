using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using NEAT_HARRIS_AUDIO.UDFs;
using NEAT_HARRIS_AUDIO.AppConfig;
using NEAT_HARRIS_AUDIO.Database;
using NEAT_HARRIS_AUDIO.SDriver;
using System.Text.RegularExpressions;
using System.Diagnostics;
using System.Runtime.InteropServices;
using static NEAT_HARRIS_AUDIO.UDFs.UDF;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Reflection;
using System.IO;
using Microsoft.Office.Interop.Excel;
using System.EnterpriseServices;
using Renci.SshNet;
using System.Web.Services;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Threading.Tasks;
using NEAT_HARRIS_AUDIO.TestProcess.FRQ_MIC_AUT;


namespace NEAT_HARRIS_AUDIO 
{
    public partial class FormMain : Form
    {
        /*++++++++++++++++++++++++++++++++++++++++++++++++++++
        * 窗口自动调节相关
        * --------------------------------------------------*/
        public static int g_iFormWidth = new int();  //窗口宽度
        public static int g_iFormHeight = new int(); //窗口高度
        public static int g_iStatusStripHeight = new int(); //状态栏
        public static float g_fWidthScaling = 1.0f; //宽度缩放比例
        public static float g_fHeightScaling = 1.0f; //高度缩放比例
        public static UDF.ComplexConSetting g_complexConSetting = new UDF.ComplexConSetting();
        /*++++++++++++++++++++++++++++++++++++++++++++++++++++
        * 指令相关
        * --------------------------------------------------*/
        public static bool g_bRecvTvPortData = true;   //接收 Port 数据
        public static int g_iCmdDelay = new int();  //指令延时
        public static byte[] g_byCmdBuf = new byte[2048]; //命令缓冲区
        public static byte[] g_IOCmdBuf = new byte[2048]; //命令缓冲区
        public static byte[] g_byCmdRtn = new byte[4096]; //命令回传值
        public static byte[] g_byGdmRtn = new byte[512];   //GDM
        public static string g_sCmdRtnHexText = string.Empty;    //命令回传值16进制文本
        public static string g_sCmdRtnStrText = string.Empty;    //命令回传值-普通字符串文本
        public static string g_sCmdRtnCurStrText = string.Empty;   //命令回传－实时文本
        public static string g_sGdmRtnText = string.Empty; //GDM回传值
        public static bool g_bCmdWorkFlag = new bool(); //命令运行标志
        public static bool g_bWorkFlag = new bool(); //程序运行flag
        public static bool g_bRTACKFlag = new bool(); //程序运行flag
        public static bool g_bPortLogStart = new bool();   //端口log Start
        public static bool g_bPortLogStop = new bool();    //端口log Stop  
        public static bool g_bIO_Singal = new bool();    //到位信号的标志位
        public static bool g_bAutoScan = new bool();    //自动扫描的标志位
        public static bool g_bCheckusb_pass = new bool();    //三星机种USB的标志位
        public static bool g_bSj_check_ng = new bool();    // 视觉检测NG的标志位
        public static bool g_bSj_check_pass = new bool();    //视觉检测PASS的标志位
        public static bool g_bAuto_Write_SN_ETH_DIDEKY = new bool();

        public static string curBarcode_So = string.Empty;
        public static string curBarcode_PartNo = string.Empty;
        public static string curBarcode_Count = string.Empty;
        public static DateTime curBarcode_sTime;

        public static bool curBarcode_bRework = new bool();
        public static string curLine_MLine = string.Empty;
        public static string curLine_Usercode = string.Empty;

        public static bool timeGroup_DayWork = new bool();
        public static string timeGroup_BeginTime = string.Empty;  //BeginTime As String      '工作开始时间
        public static string timeGroup_OverTime = string.Empty; // OverTime As String     '工作结束时间
        public static string timeGroup_FreeTimeFirstStart = string.Empty;  
        public static string timeGroup_FreeTimeFirstEnd = string.Empty;

        public static string timeGroup_FreeTimeSecondStart = string.Empty;
        public static string timeGroup_FreeTimeSecondEnd = string.Empty;

        public static string timeGroup_EatTimeFirstStart = string.Empty;
        public static string timeGroup_EatTimeFirstEnd = string.Empty;

        public static string timeGroup_EatTimeSecondStart = string.Empty;
        public static string timeGroup_EatTimeSecondEnd = string.Empty;

        public static int timeGroup_FreeTimeFirstCount = new int();
        public static int timeGroup_FreeTimeSecondCount = new int();

        public static int timeGroup_EatTimeFirstCount = new int();
        public static int timeGroup_EatTimeSecondCount = new int();

        public static bool b_changeTime = new bool();
        public static string s_changeSo = string.Empty;
        public static int i_changeNum = new int(); 
        public static int Plan_Qty = new int();

        public static DateTime g_dOracle_time = g_dOracle_time.Date;
        public static DateTime g_dSql_time = g_dSql_time.Date;
        public static DateTime g_Computer_time;
        public static uint g_iRcvPortLogNum = new uint();  //端口接收数据次数


        public delegate void ShowTvPortMsgFunc(string msg);
        public static ShowTvPortMsgFunc ShowTvPortMsg;

        public static bool g_bXM_RZ2L = false;   //XM RX
        public static bool g_bXM_RZ3L = false;   // XM RX
        public static bool g_bXM_RZ4L = false;   //XM R
        public static bool g_bXM_RZ5L = false;   //XM R
        public static bool g_bXM_RZ6L = false;   //XM R
        public static bool g_bXM_RZ7L = false;   //XM
        public static bool g_bXM_RZ8L = false;   //XM RX
        public static bool g_bXM_RZ9L = false;   //XM RX
        public static bool g_bXM_RZAL = false;   //XM RX
        public static bool g_bXM_RZBL = false;   //XM RX
        public static bool g_bXM_RZCL = false;   //XM RX

        public static bool g_bXM_DZ3L = false;   //ES
        public static bool g_bXM_DZ4L = false;   //
        public static bool g_bXM_DZCL = false;   //
        public static bool g_bXM_DZDL = false;   //
        public static bool g_bXM_DZ9L = false;   //
        public static bool g_bXM_DZFL = false;   //
        public static bool g_bXM_DZGL = false;   //
        public static bool g_bXM_DZYL = false;   //
        public static bool g_bXM_DZZL = false;   //

        public static bool g_bXM_DZEL = false;   //  EA 16G
        public static bool g_bXM_DZWL = false;   //  EA 16G
        public static bool g_bXM_DZXL = false;   //  EA 16G

        public static bool g_bXM_DZ5L = false;   //EA75
        public static bool g_bXM_DZJL = false;   //
        public static bool g_bXM_DZ7L = false;   //
        public static bool g_bXM_DZ8L = false;   // 
        
        public static bool g_bXM_DZHL = false;   //   EA 8G
        public static bool g_bXM_DZIL = false;   //  
        public static bool g_bXM_DZVL = false;   //  EA 32G
        public static bool g_bXM_DZUL = false;

        public static bool g_bXM_DZLL = false;   //A75 A75竞技版 DZKL
        public static bool g_bXM_DZKL = false;   //A75 A75 Pro DZNL
        public static bool g_bXM_DZNL = false;   //A75 HKC DZNL
        public static bool g_bXM_DZML = false;
        public static bool g_bXM_DZQL = false;
        public static bool g_bXM_DZPL = false;

        public static bool g_bXM_RZFL = false;  // Redmi A75
        public static bool g_bXM_RZGL = false;

        public static bool g_bXM_DZTL = false;  //A50
        public static bool g_bXM_DZOL = false;
        public static bool g_bXM_RZEL = false;

        public static bool g_bXM_WZ2L = false;   //EA
        public static bool g_bXM_WZ3L = false;   //
        public static bool g_bXM_WZ4L = false;   //
        public static bool g_bXM_WZ5L = false;   //
        public static bool g_bXM_WZ6L = false;   //
        public static bool g_bXM_WZ7L = false;   //


        /*++++++++++++++++++++++++++++++++++++++++++++++++++++
        * 其他
        * --------------------------------------------------*/
        public static bool g_btest = false;   //
        public static bool g_bAdbProcessExited = new bool();  //ADB 进程退出标志
        static UDF.RunMode g_runMode = new UDF.RunMode();       //程序工作模式, 例如 RunMode.RST 或 RunMode.MHL
        public static bool g_bRecvFlag = false;     //服务器返回消息开关
        public static bool g_bChangeModel = false;     //服务器返回消息开关
        public static string g_sRecvMsg = "";    //服务器返回的消息
        public static string g_sFwVer1 = string.Empty;  //数据库中的 FW ver1
        public static string g_sFwVer2 = string.Empty;  //数据库中的 FW ver1
        public static string g_sTAG = string.Empty;  //数据库中的 FW ver1
        public static int g_iTimerCycle = new int();   //程序测试过程计时器
        public static bool g_bSubProFlag = new bool();  //子程序运行 flag
        public static bool g_bPortErr = new bool();    //端口错误
        public static bool g_bPrventPortErr = true;     //端口错误阻止标志,立即停止不再继续
        public const string g_sVersion = "Ver: 2024-07-10.01";  //程序状态栏显示的版本
        public static string g_sAdcProgInfo = string.Empty;
        public static string g_sLogFileName = DateTime.Now.ToString("yyyyMMdd") + ".txt";   //日志文件后缀名，例 *20171101.txt
        //NFA1.20200706.0027_163302100
        //NFA1.20210213.0033_255688573
        public string g_sArranFUDVer = "NFA1.20211012.0955_386672040";    //FW烧录工具VERSION
        public string g_sArranFUDVer2 = "NFA1.20211012.0955_386672040";    //FW烧录工具SECURE
        public string g_sArranFUDVer3 = "NFA1.20211012.0955_386672040";    //FW烧录工具NONSECURE
        //NFB1.20200706.0036_163305256
        //NFB1.20210213.0007_255688428
        public string g_sBarraFUDVer = "NFB1.20211012.1033_386672698";    //FW烧录工具VERSION
        public string FW_TEMP = "";
        //NFC1.20200909.0117_187561005
        //NFC1.20201119.0019_218193544
        //NFC1.20210213.0020_255688428
        public string g_sCardFUDVer = "NFC1.20210213.0020_255688428";    //FW烧录工具VERSION
        public string g_so = "";
        readonly static double[] g_dLightLuxSpec = new double[2] { 1d, 1000d };
        /*++++++++++++++++++++++++++++++++++++++++++++++++++++
        * 工单初始化相关
        * 
        * 通常情况下一个工单内的卡关的信息是一致的,
        * 所以应该只在工单切换初始时查询一次这些信息,而无需每次都进行查询
        * (例如,无需每次都要从数据库或其他网络上查询当前机种应该卡关的FW版本,测试规格,测试项目)
        * --------------------------------------------------*/
        static uint g_iPtInitFlag = new uint();    //工单初始化标志。工单切换后
        const uint INIT_ZERO = 0;   //工单初始化标志－重置
        const uint INIT_FW = 1; //FW 已下载
        const uint INIT_BTRSSI = 2; //BTRSSI 已下载
        const uint INIT_GETTESTITEM = 4;    //测试项 已下载
        const uint INIT_DATA_STYLE = 8;     //DataGridView 控件样式已重置

        public delegate void HotKeyCallBackHanlder();

        private int keyid = 10;
        private Dictionary<int, FormMain.HotKeyCallBackHanlder> keymap = new Dictionary<int, FormMain.HotKeyCallBackHanlder>();
        //public bool BWrite { get => bWrite; set => bWrite = value; }

        //public static Form msgTip = new MsgTip();

        public static IntPtr g_msgTipHwnd = IntPtr.Zero;

        public static bool boolValue = true;
        public static string str_boolValue = "";
        public static bool UploadFile_boolValue = true;
        public static string strUploadFileErrMsg = "";
        public static string errotStatus = "begin";

        public static string A1T5station_flag = "initial";
        //public static string A1T5_OKNG_flag   = "OK";
        public static string A1_log_name = "";
        public static string T5_log_name = "";
        public static bool initail_log_bool = true;

        public static string dixieFwVer = "";
        public static string dixieApkVer = "";

        public static bool boolTonalNoiseA1 = true;
        public static bool boolTonalNoiseT5 = true;

        //===(key f4)====
        public bool isProcessing = false; // 全域變數或類別成員textBoxSn_KeyPress
        public bool ProcessBegin = false;
        //public static Stopwatch stopwatchF4 = new Stopwatch();//計時器


        public static bool logFlag = true;
        public string strLogFileName = "";

        //== (neat harris) ===
        public static int ngCnt = 0;
        public string SoftwareVersion
        {

          get
            {
                System.Reflection.Assembly assembly = System.Reflection.Assembly.GetExecutingAssembly();
                var version = assembly.GetName().Version;
                //return string.Format(" V{0}.{1}.{2}.G{3}", version.Major, version.Minor, version.Build, version.MinorRevision);
                return string.Format(" V{0}.{1}.{2}", version.Major, version.Minor, version.Build);
            }
            
        }
#region 窗口调节相关
/*++++++++++++++++++++++++++++++++++++++++++++++++++++
* 此块用于窗口自动调节相关
* --------------------------------------------------*/
/// <summary>
/// 记录控件集初始信息
/// </summary>
/// <param name="cons">控件集</param>
private void InitConTag(Control cons)
        {
            foreach (Control con in cons.Controls) //遍历控件集
            {
                con.Tag = con.Left + "," + con.Top + "," + con.Width + "," + con.Height + "," + con.Font.Size + "," + con.Font.Style;
                if (con.Controls.Count > 0) //处理子控件
                {
                    InitConTag(con);
                }
            }
        }
        /// <summary>
        /// 重新调整控件集显示
        /// </summary>
        /// <param name="widthScaling">窗口宽度缩放比例</param>
        /// <param name="heightScaling">窗口高度缩放比例</param>
        /// <param name="cons">控件集</param>
        private void ResizeCon(float widthScaling, float heightScaling, Control cons)
        {
            float fTmp = new float();

            foreach (Control con in cons.Controls) //遍历控件集
            {
                string[] conTag = con.Tag.ToString().Split(new char[] { ',' });
                fTmp = Convert.ToSingle(conTag[0]) * widthScaling;
                con.Left = (int)fTmp;
                fTmp = Convert.ToSingle(conTag[1]) * heightScaling;
                con.Top = (int)fTmp;
                fTmp = Convert.ToSingle(conTag[2]) * widthScaling;
                con.Width = (int)fTmp;
                fTmp = Convert.ToSingle(conTag[3]) * heightScaling;
                con.Height = (int)fTmp;
                fTmp = Convert.ToSingle(conTag[4]) * heightScaling;
                con.Font = new System.Drawing.Font("", (fTmp == 0) ? 0.1f : fTmp, (FontStyle)Enum.Parse(typeof(FontStyle), conTag[5]));
                if (con.Controls.Count > 0) //处理子控件
                {
                    ResizeCon(widthScaling, heightScaling, con);
                }
            }
        }
        /// <summary>
        /// 记录复杂控件初始信息
        /// </summary>
        private void InitComplexCon()
        {
            //g_complexConSetting.sStatusStripVersion = this.statusStripVersion.Height + "," + this.toolStripStatusLabel1.Width + "," + this.toolStripStatusLabel2.Width;
        }
        /// <summary>
        /// 重新调整复杂控件显示
        /// </summary>
        /// <param name="widthScaling">窗口宽度绽放比例</param>
        private void ResetComplexCon(float widthScaling, float heightScaling)
        {
            float fTmp = new float();
            string[] conTag;

            if ((g_iPtInitFlag & INIT_DATA_STYLE) == INIT_DATA_STYLE)
            {
                conTag = g_complexConSetting.sDataGradView.Split(new char[] { ',' });
                fTmp = Convert.ToSingle(conTag[0]) * widthScaling;
                this.dataGridViewTestData.RowHeadersWidth = (int)fTmp;
                for (int i = 0; i < this.dataGridViewTestData.ColumnCount; i++)
                {
                    fTmp = Convert.ToSingle(conTag[i + 1]) * widthScaling;
                    this.dataGridViewTestData.Columns[i].Width = (int)fTmp;
                }
            }

            conTag = g_complexConSetting.sStatusStripVersion.Split(new char[] { ',' });
            fTmp = Convert.ToSingle(conTag[0]) * heightScaling;
           // this.statusStripVersion.Height = (int)fTmp;
            fTmp = Convert.ToSingle(conTag[1]) * widthScaling;
            //this.toolStripStatusLabel1.Width = (int)fTmp;
            fTmp = Convert.ToSingle(conTag[2]) * widthScaling;
            //this.toolStripStatusLabel2.Width = (int)fTmp;
        }
        #endregion
        public FormMain()
        {
            InitializeComponent();
            //this.FormBorderStyle = FormBorderStyle.FixedSingle;
            g_iFormWidth = this.ClientSize.Width;
            g_iFormHeight = this.ClientSize.Height;
            //g_iStatusStripHeight = statusStripVersion.Height;
            //InitConTag(this);
            //InitComplexCon();
            //InitSerPort();
            //========
            //2024/12/21
            //直接用 Form 的 KeyDown、KeyUp 事件（僅限於該表單內有效）
           // this.KeyPreview = true;
           // this.KeyDown += FormMain_KeyDown;
          //  this.KeyUp += FormMain_KeyUp;
        }

        public void Regist(IntPtr hWnd, int modifiers, Keys vk, FormMain.HotKeyCallBackHanlder callBack)
        {
            int num = this.keyid;
            this.keyid = num + 1;
            int num2 = num;
            if (!FormMain.RegisterHotKey(hWnd, num2, modifiers, vk))
            {
                //throw new Exception("注册失败！");
            }
            this.keymap[num2] = callBack;
        }

        public void UnRegist(IntPtr hWnd, FormMain.HotKeyCallBackHanlder callBack)
        {
            foreach (KeyValuePair<int, FormMain.HotKeyCallBackHanlder> current in this.keymap)
            {
                if (current.Value == callBack)
                {
                    FormMain.UnregisterHotKey(hWnd, current.Key);
                    break;
                }
            }
        }

        public void ProcessHotKey(Message m)
        {
            if (m.Msg == 786)
            {
                int key = m.WParam.ToInt32();
                FormMain.HotKeyCallBackHanlder hotKeyCallBackHanlder;
                if (this.keymap.TryGetValue(key, out hotKeyCallBackHanlder))
                {
                    hotKeyCallBackHanlder();
                }
            }
        }
        protected override void WndProc(ref Message m)
        {
            this.ProcessHotKey(m);
            base.WndProc(ref m);
        }

        private void FormMain_Load(object sender, EventArgs e)
        {
           
            //string nul;
            //解决 adb.exe bug
            //RunAdbCmd("taskkill /f /im adb.exe /t", out nul, 1);

            //初始化界面一

            int cwidth = System.Windows.Forms.SystemInformation.WorkingArea.Width;
            int cheight = System.Windows.Forms.SystemInformation.WorkingArea.Height;
            int width = this.Size.Width;
            int height = this.Size.Height;
            //this.Location = new System.Drawing.Point((cwidth - width) / 2, 0);
            this.Location = new System.Drawing.Point((cwidth - width) / 2, 0);
            this.Regist(base.Handle, 0, Keys.Escape, new FormMain.HotKeyCallBackHanlder(this.CallBack_Esc));
            this.Regist(base.Handle, 0, Keys.F4, new FormMain.HotKeyCallBackHanlder(this.CallBack_F4));

            //toolStripStatusLabel2.Text = g_sVersion;
            dataGridViewTestData.RowHeadersVisible = false;
            g_bIO_Singal = false;
            g_bAutoScan = false;
            g_bSj_check_ng = false;
            g_bSj_check_pass = false;
            g_bCheckusb_pass = false;
            g_bIO_Singal = false;
            g_bChangeModel = true;
            g_bAuto_Write_SN_ETH_DIDEKY = false;
            comboBoxCmdDelay.SelectedIndex = 0;

            //自动更新
            //AutoUpdate();
            //AutoUpdateFile();
            //GlobalConfig.sCmd3Path；
            if (GlobalConfig.LoadIniSettings() == false)
            {
                MessageBox.Show("配置档错误");
                //Application.Exit();
            }
            //GlobalConfig.sCmd3Path;
            //更新程序模式
            //if (GlobalConfig.sMesEid.Substring(2, 3) == "HIP")
            //{
            //    g_runMode = UDF.RunMode.HIP;
            //    labelProgMode.Text = Text = "Hi-Pot TEST";
            //    toolStripStatusLabel1.Text = "Welcome to use Hi-Pot project";
            //}
            //else if (GlobalConfig.sMesEid.Substring(2, 3) == "FTA")
            //{
            //    g_runMode = UDF.RunMode.FTA;
            //    labelProgMode.Text = Text = "FTA TEST";
            //    toolStripStatusLabel1.Text = "Welcome to use FTA-Test project";
            //}
            //else if (GlobalConfig.sMesEid.Substring(2, 3) == "PRE")
            //{
            g_runMode = UDF.RunMode.PRE;
            labelProgMode.Text = Text = "AP TEST";

            InitSerPort();  //初始化串口

            //string[] ports = System.IO.Ports.SerialPort.GetPortNames();
            //if (ports.Length == 0)
            //{
            //    MessageBox.Show("本机没有串口！");ap.rakenpd.com
            //}


            //Array.Sort(ports);
            //serialPort.PortName = "COM" + GlobalConfig.iMhlPort;
            //serialPort.BaudRate = 115200;
            //serialPort.DataBits = 8;
            //serialPort.StopBits = System.IO.Ports.StopBits.One;
            //serialPort.Encoding = System.Text.Encoding.GetEncoding("GB2312");
            //try
            //{
            //    serialPort.Open();
            //}
            //catch (Exception ex)
            //{
            //    serialPort = new System.IO.Ports.SerialPort();
            //    MessageBox.Show(ex.Message);
            //    return;
            //}

            //if (GlobalConfig.iRunMode != 1)
            //{
            //    DialogResult UserSelect = MessageBox.Show(null, "用户选择了测试模式，不会上传过站信息，确定继续？\n\nRunMode:0\t测试模式，不上传过站信息\nRunMode:1\t正常测试，上传过站信息\n",
            //                "提示", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            //    if (UserSelect == DialogResult.No)
            //    {
            //        Application.Exit();
            //    }
            //}
            if (GlobalConfig.iRunMode == 1)
            {
                button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
                if (SDriverX.SDriverInit() == false)
                {
                    MessageBox.Show(null, "连接SDriver服务器失败", "SDriver 初始化失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    SetMsg("连接后台AP服务器 ap.rakenpd.com 数据库错误", UDF.COLOR.FAIL);
                    System.Windows.Forms.Application.Exit();
                }

                if (Oracle.Open("Provider= MSDAORA.1;Data Source=AVTCMES;User ID=MESUSR;Password=musrtest1;Persist Security Info=True") == false)
                {
                    SetMsg("ORACLE Connect fail", UDF.COLOR.FAIL);
                    System.Windows.Forms.Application.Exit();
                }
            }
            else
            {
                button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(128)))), ((int)(((byte)(0)))));
            }
            //if (Sql.Open("Data Source=192.168.158.29;Initial Catalog=RAKEN_TE; User ID=mes;Password=mesuser") == false)
            //{
            //    SetMsg("连接SQL 192.168.158.29 数据库错误", UDF.COLOR.FAIL);
            //    Application.Exit();
            //}
            //else
            //{
            //    Sql.DefaultDatabase = Sql.DatabaseOpt.RAKEN_TE;
            //}


            //Match match = Regex.Match(g_sVersion, @"(?<=\d{2}).*\.\d{2}$");
            //if (match.Success)
            //{
            //    g_sAdcProgInfo = "N_1_" + match.Value;
            //}
            //else
            //{
            //    g_sAdcProgInfo = "N_1_19-01-01.01";
            //}
            timerCycle.Enabled = true;
            textBoxSn.Focus(); 
            #region 初始化窗口界面二
            textBoxMeseid.Text = GlobalConfig.sMesEid;
            g_Computer_time = GetComputerStartTime();

            //textBoxDC.Text = GlobalConfig.sBtMac;     //测试
            //textBoxRC_SN.Text = GlobalConfig.sSsid;    //测试
            //textResult.Text = GlobalConfig.sFw + "/" + GlobalConfig.sFw2;       //测试
            #endregion


            //2014/11/19 thai for display version
            this.Text += ", Version: " + SoftwareVersion;


        }

        private void FormMain_FormClosed(object sender, FormClosedEventArgs e)
        {
            string nul;
            this.UnRegist(base.Handle, new FormMain.HotKeyCallBackHanlder(this.CallBack_Esc));
            this.UnRegist(base.Handle, new FormMain.HotKeyCallBackHanlder(this.CallBack_F4));
            Oracle.Close();
            Sql.Close();
            RunAdbCmd("taskkill /f /im adb.exe /t", out nul, 1);
            Process.GetCurrentProcess().Kill();
        }

        private void FormMain_Resize(object sender, EventArgs e)
        {
            //if (this.WindowState == FormWindowState.Minimized) return;

            ////调整窗口大小
            //if (g_iFormWidth == 0 || g_iFormHeight == 0) return;
            //g_fWidthScaling = (float)this.ClientSize.Width / (float)g_iFormWidth;
            //g_fHeightScaling = ((float)(this.ClientSize.Height)) / ((float)(g_iFormHeight));
            //if (g_fWidthScaling < 0.2f || g_fHeightScaling < 0.2f) return;
            //ResizeCon(g_fWidthScaling, g_fHeightScaling, this);
            //ResetComplexCon(g_fWidthScaling, g_fHeightScaling);

        }
        private void FormMain_Shown(object sender, EventArgs e)
        {

        }

        private void buttonExit_Click(object sender, EventArgs e)
        {
            Close();
        }

        //public string sn
        //{
        //    get
        //    {
        //        return string.Empty;
        //    }
        //    set
        //    {
        //        this.textBoxSn.Text = value;
        //    }
        //}
        ///  获取系统开机时间 
        ///
        ///
        private void textBoxSn_KeyPress(object sender, KeyPressEventArgs e)//@@@
        {
            string sn = string.Empty;
            if (e.KeyChar == 13)    //回车键
            {

                //鎖住所有「輸入、點擊」控制項，但還是想讓使用者能夠移動或關閉表單
                LockAllControls(true);
                isProcessing = true;


                sn = textBoxSn.Text.Trim().ToUpper();

                if (sn.Length == 0) 
                {
                    LockAllControls(false);//unlock
                    isProcessing =false;
                    return; 
                }
                logFlag = true;

                Edradour_SetBurnInOff();

                textBoxSn.Enabled = false;
                SDriverX.g_modelInfo.sSn = sn;
                timerCycle.Enabled =false;
                g_Computer_time = GetComputerStartTime();
                
  
                if (GlobalConfig.iRunMode == 1)
                {

                    if (PreCheckTRID(sn) == false)
                    {
                        //重置焦点输入
                        if (g_bAutoScan == false)
                        {
                            this.textBoxSn.Enabled = true;
                            this.textBoxSn.Focus();
                            this.textBoxSn.SelectAll();
                        }
                        FW_TEMP = "";
                        ResetUI();
                        LockAllControls(false);//unlock
                        isProcessing = false;
                        return;
                    }

                }
                InitUI();
                DateTime dStartTime = DateTime.Now;
              
                Stopwatch stopwatch = null;


                //[Harris]
                
                    A1T5station_flag = "A1";
                    savelogs($"[script version] :{SoftwareVersion}");
                    stopwatch = new Stopwatch();//計時器
                    stopwatch.Start(); // 開始計時
 
                    System.Threading.Thread.Sleep(3000);

                    boolValue = true;

                    if (AP_AUTO_TEST_HARRIS() == false)
                    {
                          ngCnt = 2;

                        if (GlobalConfig.iRunMode == 1)   //上传过站信息
                        {
                            savelogs("[Test item name] : 上传过站信息 ");
                            SetMsg("send mes route data...", UDF.COLOR.WORK);

                            strOKNG = "NG";
                            //savelogs("GlobalConfig.sMesEid =" + GlobalConfig.sMesEid + SDriverX.g_modelInfo.sSn + strOKNG);


                            savelogs($"send: INS_check_3T({sn}, {GlobalConfig.sMesEid}, {strOKNG}, , , TestUser)");
                            SDriverX.INS_check_3T_Webservice(GlobalConfig.sMesEid, sn, strOKNG);
                            savelogs($"get:INS_check_3T result({SDriverX.g_sRecvMsg})");

                            savelogs("g_sRecvMsg =" + SDriverX.g_sRecvMsg);


                            savelogs($"Send: CHK_MES_ROUTE({GlobalConfig.sMesEid}, {sn})");
                            if (SDriverX.CHK_MES_ROUTE_Webservice(GlobalConfig.sMesEid, sn, "TestUser") == false)
                            {
                                savelogs($"get: CHK_MES_ROUTE result({SDriverX.g_sRecvMsg})");
                     
                                stopwatch.Stop();

                       
                                savelogs(@"test result (NG), \ " + "Error code: A20N19 " + str_boolValue + @"\, Test duration (seconds)" + stopwatch.Elapsed.ToString());

        
                                //SDriverX.INS_MES_STATION_Webservice(GlobalConfig.sMesEid, sn, "A20");


                                ResetUI();
                                LockAllControls(false);//unlock
                                isProcessing = false;
                                return;
                            }

                            //savelogs("Insert_ORALCEdatabaseNG-ap NG");
                            savelogs("INS_check_3T_Webservice - NG");
                            savelogs("[Test item name] : 上传过站信息 /PASS");
                        }


                        stopwatch.Stop();

                        str_boolValue = str_boolValue.Replace("xxx", "");
                        SetMsgCntA1T5App(@"test result (NG), \ " + "Error code: A20 " + str_boolValue, UDF.COLOR.FAIL);
                        savelogs(@"test result (NG), \ " + "Error code: A20 " + str_boolValue + @"\, Test duration (seconds)" + stopwatch.Elapsed.ToString());


                        ResetUI();
                        LockAllControls(false);//unlock
                        isProcessing = false;
                        return;
                    }



                //Insert_Mes_qty(SDriverX.g_modelInfo.sSn);
                if (ngCnt > 0)
                {
                    ngCnt--;
                }
                if (GlobalConfig.iRunMode == 1 && ngCnt == 0)   //上传过站信息
                {
                    savelogs("[Test item name] : 上传过站信息 ");
                    SetMsg("send mes route data...", UDF.COLOR.WORK);
                    strOKNG = "OK";
                    /////step1: get sn = SDriverX.g_modelInfo.sSn;

                    savelogs($"send: INS_check_3T({sn}, {GlobalConfig.sMesEid}, {strOKNG}, , , TestUser)");
                    ////step1: run mes interface, run inside set SDriverX.g_modelInfo.sSn = 0
                    SDriverX.INS_check_3T_Webservice(GlobalConfig.sMesEid, sn, strOKNG);

                    savelogs($"get:INS_check_3T result({SDriverX.g_sRecvMsg})");

          
                    savelogs("INS_check_3T_Webservice: result id= " + GlobalConfig.sMesEid + "sn=" + sn);

                    // tmpSn = SDriverX.g_modelInfo.sSn;
                    // savelogs("1.INS_MES_STATION_Webservice: id= " + GlobalConfig.sMesEid + "sn=" + textBoxSn.Text);
                    savelogs($"Send: CHK_MES_ROUTE({GlobalConfig.sMesEid}, {sn})");


                    if (SDriverX.CHK_MES_ROUTE_Webservice(GlobalConfig.sMesEid, sn, "TestUser") == true )
                    {
                        // save check route to log
                        savelogs($"get: CHK_MES_ROUTE result({SDriverX.g_sRecvMsg})");
                        //save send MES pass travel to log
                        savelogs($"Send: INS_MES_STATION({GlobalConfig.sMesEid}, {sn},TestUser, N/A);");
                        if (SDriverX.INS_MES_STATION_Webservice(GlobalConfig.sMesEid, sn, "N/A") == false)
                        {
                            savelogs($"get: INS_MES_STATION result({SDriverX.g_sRecvMsg})");

                             SetMsg("mes route data send fail" + SDriverX.g_modelInfo.sErr_msg, UDF.COLOR.FAIL);
                            

                            ResetUI();
                            LockAllControls(false);//unlock
                            isProcessing = false;
                            return;
                        }
                        savelogs("2.INS_MES_STATION_Webservice: result = " + SDriverX.g_sRecvMsg);
                    }
                   
                   
                    savelogs("Insert_ORALCEdatabase - ap ok");
                    strOKNG = "OK";
       
                    
                   // Insert_ORALCEdatabase("ap ok");
                    savelogs("[Test item name] : 上传过站信息 /PASS");
                }
              

                if (g_bAutoScan == true)
                {
                    IO_Card_Output("1", 300);
                }
                //timeA 表示需要计算
                //DateTime timeB = DateTime.Now;  //获取当前时间
                //TimeSpan ts = timeB - timeA;    //计算时间差
                //string time = ts.TotalSeconds.ToString();   //将时间差转换为秒
                //return time;
                //pass:
                
                DateTime dEndTime = DateTime.Now;
                TimeSpan ts = dEndTime - dStartTime;
                int time = Convert.ToInt32(DiffSeconds(dStartTime, dEndTime));   //将时间差转换为秒
                textBoxCycle.Text = Convert.ToString(time);
                strOKNG = "OK";

                //Insert_ORALCEdatabase("Time:" + time + "s || FW:" + textBoxFW.Text);
                if (ngCnt != 0)
                {
                    SetMsg("It needs to pass two consecutive tests to be considered a pass! Please tested again! ", UDF.COLOR.PASS);
                    Thread.Sleep(1000);
                    SetMsg("Nó cần phải vượt qua hai bài kiểm tra liên tiếp để được coi là đạt! Vui lòng kiểm tra lại!", UDF.COLOR.PASS);
                }
                else
                {
                    SetMsg("PASS！Please input sn", UDF.COLOR.PASS);
                }         
                stopwatch.Stop();
                savelogs("test result (OK ), \"null\", Test duration (seconds)" + stopwatch.Elapsed.ToString());
                

                //========
                /*  (no use)
                if (check_all_log("TEST_PASS") == true)
                {
                    savelogs("[Test item name] : check_all_log/PASS");
                }*/

                g_bIO_Singal = false;
                g_bChangeModel = false;
                ResetUI();
            }
            LockAllControls(false);//unlock
            isProcessing = false;

            return;
        }



        private void button1_Click(object sender, EventArgs e)
        {
            //string ack = string.Empty;
            //RunAdbCmd("adb shell am broadcast -a com.amtran.factory.SetFactoryMode --ez setMode 1", out ack);
            //InitUI();
            //if (PRE_MainTestProcess())
            //    SetMsg("PASS！请输入下一台TRID", UDF.COLOR.PASS);
            //ResetUI();
            //SDriverX.g_modelInfo.sSn = "55ME00123456788";
            ////Barra_GetMAC(UDF.MAC_TYPE.WIFI);
            //WriteExtSn();
            //PRE_Barra_DEBUG();
            //Arran_UpgradeFW1();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            string ack;
            RunAdbCmd("adb shell cat /sdcard/Download/command_ack.txt", out ack);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            //string ack;
            //RunAdbCmd("adb shell am broadcast -a com.amtran.factory.GetFactoryMode", out ack);

            UpdateBiTime();
        }

        private void button4_Click(object sender, EventArgs e)
        {
            string ack;
            RunAdbCmd("adb shell cat /sdcard/Download/command_ack.txt", out ack);
        }

        private void timerCycle_Tick(object sender, EventArgs e)
        {
            //g_iTimerCycle++;
            //textBoxCycle.Text = g_iTimerCycle.ToString();
            this.TopMost = true;
        }



        private void listBoxSetup_DoubleClick(object sender, EventArgs e)
        {
            if (listBoxSetup.SelectedIndex < 0) return;
            MessageBox.Show(listBoxSetup.Items[listBoxSetup.SelectedIndex].ToString());
        }

        private void buttonSetting_Click(object sender, EventArgs e)
        {
            FormSetting FRM = new FormSetting();

            FRM.Show();
        }

        private void serialPortIOCard_DataReceived(object sender, System.IO.Ports.SerialDataReceivedEventArgs e)
        {
            string str = string.Empty;
            g_sCmdRtnStrText = string.Empty;
            int i = 0;
            byte[] buf = new byte[256];
            try
            {
                System.Windows.Forms.Application.DoEvents();
                //Thread.Sleep(20);
                int n = serialPortIOCard.BytesToRead;
                serialPortIOCard.Read(buf, 0, n);                //1.缓存数据                           
                for (i = 0; i < 8; i++)  //for (i = 0; i < g_byCmdRtn[13]; i++)
                {
                    str = Convert.ToString(buf[i], 16);// 数字转十六机制
                    if (str.Length == 1)//如果我们获取的值是一位我们在前面补个0;
                    {
                        g_sCmdRtnStrText = g_sCmdRtnStrText + (" 0" + str);
                    }
                    else
                    {
                        g_sCmdRtnStrText = g_sCmdRtnStrText + (" " + str);//两个值就在前面加一个空格分隔 
                    }
                }
            }
            catch (Exception ex)
            {
                serialPort = new System.IO.Ports.SerialPort();
                MessageBox.Show(ex.Message);
                return;
            }
            if ((buf[0] != 204) || (buf[1] != 221) || (buf[2] != 1))
            {
                g_bSj_check_ng = false;
                g_bSj_check_pass = false;
                g_bCheckusb_pass = false;
                g_bIO_Singal = false;
                return;
            }
            if (buf[5] == 8)
            {
                g_bCheckusb_pass = true;  //三星机种USB的标志位  //IO CARD 到位第四个INPUT
            }
            else if (buf[5] == 4) //IO CARD 到位第三个INPUT
            {
                g_bSj_check_ng = true;
            }
            else if (buf[5] == 2 || buf[5] == 3)  //IO CARD 到位第二个INPUT
            {
                g_bSj_check_pass = true;
            }
            else if (buf[5] == 1) //IO CARD 到位第一个INPUT
            {
                g_bIO_Singal = true;
            }
            else
            {
                g_bSj_check_ng = false;
                g_bSj_check_pass = false;
                g_bCheckusb_pass = false;
                g_bIO_Singal = false;
            }
            serialPortIOCard.DiscardInBuffer();//清除之前的缓存
        }

        private void timerIO_CARD_Tick(object sender, EventArgs e)
        {
            //发指令实时侦测IO的INPUT信号

            this.textBoxAck.Text = this.textBoxAck.Text + "侦测IO信号cmd: AA BB 01 0D 01 74";
            Write_IOCARD_OUT("AA BB 01 0D 01 74", 6, 20, 6);
        }

        private void buttonSignal_Click(object sender, EventArgs e)
        {
            //SDriverX.INS_check_3T_Webservice("1AMICV9011", "AV1-19IBOHVK-00032", "OK");
            //MessageBox.Show(SDriverX.g_sRecvMsg);
            // SDriverX.INS_MES_STATION_Webservice("1AMICV9011", "AV1-1BEBOHVK-00006");
            // detectLostDataFrequencySoundcheck("2438AP0CHAB8");
            //  APscOutputDataFormatKeyWordExcel();
            // check_result_txt("2438AP0CHAN8");
            //apOutputDataFormatKeyWordExcel();
#if false
            //==============
            //測試mes
            string msgg = "";
            int cntMes = 0;
     
            // savelogs("GlobalConfig.sMesEid =" + GlobalConfig.sMesEid + textBoxSn.Text + strOKNG);
            strOKNG = "NG";
            string strSn = "2429AP03A3D8";
            string strMesId = "1AAUTD9031";
            SDriverX.INS_check_3T_Webservice(strMesId, strSn, strOKNG);
            //3次NG
            if (SDriverX.CHK_MES_ROUTE_Webservice(strMesId, strSn, "TestUser") == false)
            {
                msgg = "[A21N22]A1三次NG 過站進TS";
                Console.WriteLine(msgg);

                SDriverX.INS_MES_STATION_Webservice(strMesId, strSn, "A21");

                ResetUI();

            }
            else 
            {
                if (strOKNG.Equals("NG"))
                {
                    cntMes++;
                }
                if (cntMes >= 3)
                {
                    for(int i=0;i<3;i++) //retry
                    {
                        bool bool_CHK_MES_ROUTE = SDriverX.CHK_MES_ROUTE_Webservice(strMesId, strSn, "TestUser");
                        modelInfoTmp.sErr_msg
                        if (bool_CHK_MES_ROUTE == false && i <=3)//retry 3次 
                        {
                            SDriverX.INS_MES_STATION_Webservice(strMesId, strSn, "A21");
                            break;
                        }
                        else 
                        {
                            msgg = "Retry MES判斷 3次 錯誤 ";
                            Console.WriteLine(msgg);
                        }
                    }
                  
                }
            }

            //==============
#endif
//==========
/*
            //Soundcheck Program not found Counter
            int scSnNotFoundCnt = 0;
            int scSnRecheckSec = 0;
            while (true)
            {

                scSnNotFoundCnt++;

                if (scSnNotFoundCnt > 3)//retry 3 times
                {
                    SetMsg("[A21N2] Soundcheck Program not found", UDFs.UDF.COLOR.FAIL);
                    //return false;
                }


                //會中斷在這邊直到user關掉
                MessageBox.Show("Soundcheck Program not found (please check again!)  \n\r  " +
                    "scSnNotFoundCnt =" + scSnNotFoundCnt +
                    "\n\r Không tìm thấy chương trình soundcheck , vui lòng kiểm tra lại SoundCheck đã bật chưa, đồng thời đưa chuột chọn khung [Input SN]");

                scSnRecheckSec = 0;
                //user關掉後等待三秒
                while (scSnRecheckSec <= 3)
                {
                    Thread.Sleep(1000);
                    scSnRecheckSec++;

                    SetMsgCntA1T5App("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)  " + scSnRecheckSec, UDFs.UDF.COLOR.WORK);
                    savelogs("等待3秒後再次確認 (Chờ 3 giây rồi xác nhận lại.)  " + scSnRecheckSec);
                }
            }
*/
//===========
            g_bIO_Singal = true;
        }

        private void buttonAutoScan_Click(object sender, EventArgs e)
        {
            g_bAutoScan = true;
            ClassFileIO.WriteIniFile("ComPort", "SICKEnable", "Y", ClassFileIO.sIniPath);
            timertest.Enabled = true;
            //InitUI();
            ResetUI();
        }

        private void buttonManScan_Click(object sender, EventArgs e)
        {
            g_bAutoScan = false;
            this.labelMsgtip.Text = "请输入标签序列号";
            this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            ClassFileIO.WriteIniFile("ComPort", "SICKEnable", "N", ClassFileIO.sIniPath);
            timertest.Enabled = false;
            //InitUI();
            ResetUI();
        }

        private void timertest_Tick(object sender, EventArgs e)
        {
            //char[] keycode = new char[13];KeyPressEventArgs
            //char Key_Char = e.KeyChar;//判断按键的 Keychar  

            if ((g_bAutoScan == true))
            {
                textBoxSn.Enabled = false;
                this.labelMsgtip.Text = "等待机台到位";
                if (this.labelMsgtip.BackColor == System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128))))))
                {
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
                }
                else if (this.labelMsgtip.BackColor == System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(255)))), ((int)(((byte)(255))))))
                {
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
                }
                else
                {
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
                }
                timerIO_CARD.Enabled = true;
                if (g_bIO_Singal == true)
                {
                    this.textBoxSn.Text = "";
                    this.labelMsgtip.Text = "机台进站自动扫描条码...";
                    timertest.Enabled = false;
                    timerIO_CARD.Enabled = false;

                    if (Sick_scan() == false)
                    {
                        timertest.Enabled = true;
                        g_bIO_Singal = false;
                        return;
                    }
                    else
                    {
                        savelogs("timertest_Tick-textBoxSn_KeyPress");
                      
                        textBoxSn_KeyPress(null, new KeyPressEventArgs((char)13));
                        LockAllControls(false);//unlock
                        isProcessing = false;
                        // 停止計時
                        //stopwatchF4.Stop();

                    }
                }
            }
            else
            {
                textBoxSn.Enabled = true;
                timertest.Enabled = false;
            }
        }
        void Insert_Mes_qty(string str)
        {
            string sql = string.Empty;
            OleDbDataReader reader;
            bool bErr = new bool();
            string m_Line = string.Empty;
            bool b_Rework = false;
            string buf = string.Empty;

            curLine_Usercode = "NA";
            curBarcode_So = SDriverX.g_modelInfo.sWord;
            curBarcode_PartNo = SDriverX.g_modelInfo.sPart_no;

            SetMsg("产量计数查询...", UDF.COLOR.WORK);

            if (isReworkSN(SDriverX.g_modelInfo.sSn) == true)
            {
                b_Rework = true;
            }
            else
            {
                b_Rework = false;
            }

            sql = string.Format("select AREANAME from machinespec where machinename ='" + GlobalConfig.sMesEid + "'");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    curLine_MLine = reader[0].ToString();
                }

            }

            sql = string.Format(" select productrequestname from producthistory where SET_SERIAL_NO='" + SDriverX.g_modelInfo.sSn + "' AND EVENTNAME ='MOVE'");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    buf = reader["productrequestname"].ToString();
                    if (buf.Substring(0, 1).ToUpper() == "R")
                    {
                        b_Rework = true;
                    }
                }

            }
            if (b_Rework == false)
            {
                try
                {
                    SetMsg("测试投入产量计数上传...", UDF.COLOR.WORK);
                    InsertQty_count();
                    m_Line = curLine_MLine;
                    Mpq(curBarcode_So, "FGD", curBarcode_PartNo, curBarcode_sTime, m_Line, curLine_Usercode);

                    i_changeNum = i_changeNum + 1;
                    if (s_changeSo != curBarcode_So || b_changeTime == true || i_changeNum == 10)
                    {
                        if (s_changeSo != curBarcode_So || b_changeTime == true)
                        {
                            i_changeNum = 1;
                        }
                        s_changeSo = curBarcode_So;

                        Insert_Rate();
                    }
                }
                catch (Exception ex)
                {
                    return;
                }
            }
        }
        void Insert_Rate()
        {
            string sql = string.Empty;
            SqlDataReader rdr = null;
            string Update_Item = string.Empty;
            string Update_Rate = string.Empty;
            string iPeriod = string.Empty;
            string sDateid = string.Empty;
            string sCurDateid = string.Empty;
            string sShift = string.Empty;           
            string diffqty = string.Empty;
            string sPart_no = string.Empty;
            string sStarttime = string.Empty;
            string Stand_Time = string.Empty;
            string iHour = string.Empty;
            string ipreHour = string.Empty;
            string sLine = string.Empty;
            string tDate = string.Empty;
            string sDate = string.Empty;
            DateTime sDatetime ;

            InitT();
            GetSqltime();
            sDatetime = g_dSql_time;
            getShiftPeriod(g_dSql_time, out sDate, out sShift);
            getQtyHour(curLine_MLine, curBarcode_sTime, out Update_Item, out Update_Rate, sShift, out iPeriod);

            //sDateid = Trim(curLine.MLine) & Format(getDayTimeStart(curBarcode.sTime, sShift), "yyyymmdd")
            //sCurDateid = Trim(curLine.MLine) & Format(curBarcode.sTime, "yyyymmdd")
            getDayTimeStart(g_dSql_time, sShift, out Stand_Time);
            sDateid = curLine_MLine + Convert.ToDateTime(Stand_Time).ToString("yyyyMMdd");
            sCurDateid = curLine_MLine + curBarcode_sTime.ToString("yyyyMMdd");
            iHour= sCurDateid + curBarcode_sTime.ToString("HH");
            if (curBarcode_sTime.ToString("HH")=="00")
            {
                ipreHour = curLine_MLine + curBarcode_sTime.AddHours(-1).ToString("yyyyMMdd") + curBarcode_sTime.AddHours(-1).ToString("HH");
            }
            else
            {
                ipreHour = sCurDateid + curBarcode_sTime.AddHours(-1).ToString("HH");
            }
            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            if (Sql.ServerExecute("select DATE_ID from Qty_Rate with(nolock) where DATE_ID= '" + sDateid + "' and Mline= 'T300'", out rdr) ==true )
            {
                rdr.Read();
                if (rdr.HasRows == false)
                {
                    rdr.Close();
                    Sql.ServerExecute("insert into Qty_Rate(DATE_ID,MLINE) values ('" + sDateid + "','T300') ", out rdr);
                }
            }
            rdr.Close(); 
            RateShow(iHour, ipreHour);
            Sql.ServerExecute("UPDATE Qty_Rate SET " + Update_Rate + "=" + Plan_Qty + "   WHERE DATE_ID='" + sDateid + "' and Mline= 'T300'", out rdr);
            rdr.Close();
        }
        void RateShow(string sHour,string spreHour)
        {
            string sql = string.Empty;
            int sqlCount = 0;
            SqlDataReader rdr = null;

            string dsr = string.Empty;
            string[] startTime=new string [1000];
            DateTime [] startTimeRs = new DateTime[1000];
            string[] Part_No = new string[1000];
            string[] PartNoNum = new string[1000];
            long TimeSpace, TimeSSpace;
            int SpaceCount = 0;
            int j = 0;
            int k = 0,kk=0;
            int iShift = 0;
            int StdQty = 0;
            int iModelCount = 0;
            long ValidTime;
            Single Day_qty, Day_SumQty, temp_QTY;
            string temp_Station = string.Empty;
            string sLine = string.Empty;
            DateTime dt;
            string timestr = string.Empty;
            string datestr = string.Empty;
            string CurTime = string.Empty;
            string dDiffTime = string.Empty;

            sLine = curLine_MLine;
            datestr= curBarcode_sTime.ToString("yyyy-MM-dd");
            CurTime = datestr+" "+ curBarcode_sTime.ToString("HH")+":59:59";
            j = 0;
            kk = 1;
            Day_qty =0;
            startTime[0] = CurTime;
            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            if (Sql.ServerExecute("select * from mpq_new with(nolock) where (dayhour='" + sHour.Substring(2) + "' or dayhour='" + spreHour.Substring(2) + "') and line='" + sLine + "' and eline='" + curLine_Usercode + "' and station='T300' order by starttime Desc", out rdr) == true)
            {
                j = 1;
                while (rdr.Read())
                {
                    Part_No[j] = rdr["PartNo"].ToString().Trim();
                    PartNoNum[j] = rdr["quantity"].ToString().Trim();
                    startTimeRs[j] = Convert.ToDateTime(rdr["startTime"].ToString().Trim());
                    sqlCount = kk;
                    j += 1;
                    kk += 1;
                    if (j >= 1000)
                    {
                        break;
                    }
                }
                for (k = 1; k < kk; k++)
                {
                    if (sqlCount <= 1)
                    {
                        startTime[k] = curBarcode_sTime.ToString("yyyy-MM-dd") + " " + curBarcode_sTime.ToString("HH") + ":00:00";
                    }
                    else
                    {
                        if (sqlCount == k && Convert.ToDateTime(startTimeRs[k].ToString("yyyy-MM-dd HH:mm:ss")) > Convert.ToDateTime(curBarcode_sTime.ToString("yyyy-MM-dd") + " " + curBarcode_sTime.ToString("HH") + " :00:00"))
                        {
                            startTime[k] = curBarcode_sTime.ToString("yyyy-MM-dd") + " " + curBarcode_sTime.ToString("HH") + ":00:00";
                        }
                        else
                        {
                            startTime[k] = startTimeRs[k].ToString("yyyy-MM-dd HH:mm:ss");
                        }
                    }
                }
            }
            rdr.Close();
            SpaceCount = j - 1;
            for ( j = 1; j < SpaceCount+1; j++)
            {
                if (Convert.ToDateTime(startTime[j-1])<=Convert.ToDateTime(datestr + " " + curBarcode_sTime.ToString("HH") + ":00:00"))
                {
                    break;
                }
                temp_QTY = 0;
                if (j>1)
                {
                    //M32ARGGB2EQH.G32QCA1
                    if (Part_No[j].Substring(13,6)!= Part_No[j-1].Substring(13, 6))
                    {
                        if (Convert.ToInt32(PartNoNum[j])>=10 && Convert.ToInt32(PartNoNum[j-1]) >= 10)
                        {
                            GetModelCount(Part_No[j - 1], iShift,out iModelCount);
                            temp_QTY = iModelCount / (480 * 60) * 1800;
                        }
                    }
                }
                GetModelCount(Part_No[j], iShift, out iModelCount); //'获取各机种的标准产量
                StdQty = iModelCount;
                GetValidTime(startTime[j], startTime[j-1],out ValidTime);
                TimeSpace = ValidTime;

                //DbStdQty = StdQty;
                //Day_qty = Day_qty + (DbStdQty / (480 * 60) * TimeSpace) - mm.StrToInt(dDiffQTY);
                Day_SumQty = StdQty;
                Day_qty = Day_qty + (Day_SumQty / (480 * 60) * TimeSpace) - temp_QTY;
            }
            Plan_Qty =Convert.ToInt16 (Day_qty);
            //数组的清空，以备下一次 iShift 循环
            for (k=0;  k<j+1;  k++)
            {
                Part_No[k] = "";
                startTime[k] = "";
            }

        }
        void GetValidTime(string FirstTime,string LastTime,out long ValidTime)
        {
            long sumT = 0;
            string datestr = string.Empty;

            datestr = curBarcode_sTime.ToString("yyyy-MM-dd");
            if  (Convert.ToDateTime(FirstTime)< Convert.ToDateTime(datestr + " " + curBarcode_sTime.ToString("HH") + ":00:00"))
            {
                FirstTime = datestr + " " + curBarcode_sTime.ToString("HH") + ":00:00";
            }
            sumT = Convert.ToInt32(DiffSeconds(Convert.ToDateTime(FirstTime), Convert.ToDateTime(LastTime)));
            // 'Remove the First FreeTime.
            if (timeGroup_FreeTimeFirstStart != "" && timeGroup_FreeTimeFirstEnd == "")
            {
                if (Convert.ToDateTime(timeGroup_FreeTimeFirstStart) >= Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_FreeTimeFirstStart) < Convert.ToDateTime(LastTime))
                {
                    if (Convert.ToDateTime(timeGroup_FreeTimeFirstEnd) <= Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - timeGroup_FreeTimeFirstCount * 60;
                    }
                    else if (Convert.ToDateTime(timeGroup_FreeTimeFirstEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(timeGroup_FreeTimeFirstStart), Convert.ToDateTime(LastTime)));
                    }
                }
                else if (Convert.ToDateTime(timeGroup_FreeTimeFirstStart) < Convert.ToDateTime(FirstTime))
                {
                    if (Convert.ToDateTime(timeGroup_FreeTimeFirstEnd) > Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_FreeTimeFirstEnd) < Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(FirstTime), Convert.ToDateTime(timeGroup_FreeTimeFirstEnd)));
                    }
                    else if (Convert.ToDateTime(timeGroup_FreeTimeFirstEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = 0;
                    }
                }
            }
            //'Remove the second FreeTime.
            if (timeGroup_FreeTimeSecondStart != "" && timeGroup_FreeTimeSecondEnd != "")
            {
                if (Convert.ToDateTime(timeGroup_FreeTimeSecondStart) >= Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_FreeTimeSecondStart) < Convert.ToDateTime(LastTime))
                {
                    if (Convert.ToDateTime(timeGroup_FreeTimeSecondEnd) <= Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - timeGroup_FreeTimeSecondCount * 60;
                    }
                    else if (Convert.ToDateTime(timeGroup_FreeTimeSecondStart) > Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(timeGroup_FreeTimeSecondStart), Convert.ToDateTime(LastTime)));
                    }
                }
                else if (Convert.ToDateTime(timeGroup_FreeTimeSecondStart) < Convert.ToDateTime(FirstTime))
                {
                    if (Convert.ToDateTime(timeGroup_FreeTimeSecondEnd) > Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_FreeTimeSecondEnd) < Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(FirstTime), Convert.ToDateTime(timeGroup_FreeTimeSecondEnd)));
                    }
                    else if (Convert.ToDateTime(timeGroup_FreeTimeSecondEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = 0;
                    }
                }
            }
            //'Remove First EatTime.
            if (timeGroup_EatTimeFirstStart != "" && timeGroup_EatTimeFirstEnd != "")
            { 
                if (Convert.ToDateTime(timeGroup_EatTimeFirstStart) >= Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_EatTimeFirstStart) < Convert.ToDateTime(LastTime))
                {
                    if (Convert.ToDateTime(timeGroup_EatTimeFirstEnd) <= Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - timeGroup_EatTimeFirstCount * 60;
                    }
                    else if (Convert.ToDateTime(timeGroup_EatTimeFirstEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(timeGroup_EatTimeFirstStart), Convert.ToDateTime(LastTime)));
                    }
                }
                else if (Convert.ToDateTime(timeGroup_EatTimeFirstStart) < Convert.ToDateTime(FirstTime))
                {
                    if (Convert.ToDateTime(timeGroup_EatTimeFirstEnd) > Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_EatTimeFirstEnd) < Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(FirstTime), Convert.ToDateTime(timeGroup_EatTimeFirstEnd)));
                    }
                    else if (Convert.ToDateTime(timeGroup_EatTimeFirstEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = 0;
                    }
                }
             }
            //'Remove Second EatTime
            if (timeGroup_EatTimeSecondStart != "" && timeGroup_EatTimeSecondEnd != "")
            {
                if (Convert.ToDateTime(timeGroup_EatTimeSecondStart) >= Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_EatTimeSecondStart) < Convert.ToDateTime(LastTime))
                {
                    if (Convert.ToDateTime(timeGroup_EatTimeSecondEnd) <= Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - timeGroup_EatTimeSecondCount * 60;
                    }
                    else if (Convert.ToDateTime(timeGroup_EatTimeSecondEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(timeGroup_EatTimeSecondStart), Convert.ToDateTime(LastTime)));
                    }
                }
                else if (Convert.ToDateTime(timeGroup_EatTimeSecondStart) < Convert.ToDateTime(FirstTime))
                {
                    if (Convert.ToDateTime(timeGroup_EatTimeSecondEnd) > Convert.ToDateTime(FirstTime) && Convert.ToDateTime(timeGroup_EatTimeSecondEnd) < Convert.ToDateTime(LastTime))
                    {
                        sumT = sumT - Convert.ToInt32(DiffSeconds(Convert.ToDateTime(FirstTime), Convert.ToDateTime(timeGroup_EatTimeSecondEnd)));
                    }
                    else if (Convert.ToDateTime(timeGroup_EatTimeSecondEnd) > Convert.ToDateTime(LastTime))
                    {
                        sumT = 0;
                    }
                }
            }
            ValidTime = sumT;
        }
        public double DiffSeconds(DateTime startTime, DateTime endTime)
        {
            TimeSpan secondSpan = new TimeSpan(endTime.Ticks - startTime.Ticks);
            return secondSpan.TotalSeconds;
        }
        public double DiffMinutes(DateTime startTime, DateTime endTime)
        {
            TimeSpan minuteSpan = new TimeSpan(endTime.Ticks - startTime.Ticks);
            return minuteSpan.TotalMinutes;
        }
        public double DiffHours(DateTime startTime, DateTime endTime)
        {
            TimeSpan HourSpan = new TimeSpan(endTime.Ticks - startTime.Ticks);
            return HourSpan.TotalHours;
        }
        void GetModelCount(string Part_No,int iShift,out int ModelCount)
        {
            string sql = string.Empty;
            SqlDataReader rdr = null;
            int dsr = 0;
            string sLine = string.Empty;

            sLine = curLine_MLine;

            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            if (Sql.ServerExecute("select * from UPH with(nolock) where partno='" + Part_No +"' and linetype='" + sLine + "'", out rdr) ==true)
            {
                rdr.Read();
                if (rdr.HasRows == false)
                {
                    rdr.Close();
                    if (Sql.ServerExecute("select * from UPH with(nolock) where partno='" + Part_No + "' and linetype='Normal'", out rdr) == true)
                    {
                        rdr.Read();
                        if (rdr.HasRows == false)
                        {
                            MessageBox.Show(null, "该线别未设定此机种的UPH,请确认线别是否设定正确？", "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                        else
                        {
                            dsr = Convert.ToInt16(rdr[2].ToString());
                        }
                    }
                }
                else
                {
                    dsr = Convert.ToInt16(rdr[2].ToString());
                }
                rdr.Close();
            }
            ModelCount = dsr;
        }
        void InitT()
        {
            string timestr = string.Empty;
            string datestr = string.Empty;
            string CurTime = string.Empty;
            string sLine = string.Empty;

            string sql = string.Empty;
            SqlDataReader rdr = null;

            timeGroup_DayWork = false;
            timestr = curBarcode_sTime.ToString("HHmmss");
            datestr = curBarcode_sTime.ToString("yyyy-MM-dd");
            CurTime = curBarcode_sTime.ToString("HH:mm:ss");

            timeGroup_FreeTimeFirstCount = 0;
            timeGroup_FreeTimeSecondCount = 0;
            timeGroup_EatTimeFirstCount = 0;
            timeGroup_EatTimeSecondCount = 0;

            timeGroup_EatTimeFirstStart = "";
            timeGroup_EatTimeFirstEnd = "";
            timeGroup_EatTimeSecondStart = "";
            timeGroup_EatTimeSecondEnd = "";

            sLine = curLine_MLine;
            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            if (Convert.ToInt32(timestr) >= 80000 && Convert.ToInt32(timestr) < 200000 )        //'8.00 Am - 8.00 Pm
            {
                if (Sql.ServerExecute("select * from LineRestTime with(nolock) where line = '" + sLine + "' and starttime < '200000' and starttime > '080000' order by period", out rdr) == true)
                {
                    while (rdr.Read())
                    {
                        //m = reader["FW_DATA"].ToString();
                        switch (rdr["period"].ToString())
                        {
                            case "3":  //10:00休息
                                timeGroup_FreeTimeFirstStart = datestr +" " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstEnd = datestr + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstCount = Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "4":  //11:00 第一次吃饭开始
                                timeGroup_EatTimeFirstStart = datestr + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_EatTimeFirstEnd = datestr + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeFirstCount = timeGroup_EatTimeFirstCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "5":
                                if (timeGroup_EatTimeFirstStart == "")
                                {
                                    timeGroup_EatTimeFirstStart = datestr + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeFirstEnd = datestr + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeFirstCount = timeGroup_FreeTimeFirstCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "8": // 15:00 下午休息
                                timeGroup_FreeTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondCount =Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "9": //16:00 晚饭开始
                                timeGroup_EatTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "10":
                                if (timeGroup_EatTimeSecondStart == "")
                                {
                                    timeGroup_EatTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeSecondEnd= datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "11":
                                //timeGroup_FreeTimeFirstStart = datestr + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            default:
                                break;
                        }
                        //rdr.NextResult();
                    }
                }
            }
            else if (Convert.ToInt32(timestr) >= 200000 && Convert.ToInt32(timestr) < 235959)        //'8.00 Pm -11.59.59
            {
                if (Sql.ServerExecute("select * from LineRestTime with(nolock) where line = '" + sLine + "' and (starttime > '200000' or starttime < '080000') order by period", out rdr) == true)
                {
                    while (rdr.Read())
                    {
                        //m = reader["FW_DATA"].ToString();
                        switch (rdr["period"].ToString())
                        {
                            case "15": //22:00 夜班第一次休息
                                timeGroup_FreeTimeFirstStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstCount = Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "16": //23:00 夜班第一次吃饭 

                                timeGroup_EatTimeFirstStart = datestr + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                if (Convert.ToInt32(rdr["endTime"].ToString().Trim())- Convert.ToInt32(rdr["startTime"].ToString().Trim())>0)
                                {
                                    timeGroup_EatTimeFirstEnd = datestr  +" " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                }
                                else
                                {
                                    timeGroup_EatTimeFirstEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") +" "+ rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeFirstCount = timeGroup_EatTimeFirstCount + Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "17": //00:00 夜班第一次吃饭
                                if (timeGroup_EatTimeFirstStart=="")
                                {
                                    timeGroup_EatTimeFirstStart = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeFirstEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") +" "+ rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeFirstCount = timeGroup_EatTimeFirstCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "20":  //3:00夜班第二次休息
                                timeGroup_FreeTimeSecondStart = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") +" " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondCount =  Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "21":  //4:00夜班早饭 
                                timeGroup_EatTimeSecondStart = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "22": // 5:00夜班早饭
                                if (timeGroup_EatTimeSecondStart=="")
                                {
                                    timeGroup_EatTimeSecondStart = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                }

                                timeGroup_EatTimeSecondEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "23": //6:00夜班早饭
                                //timeGroup_FreeTimeFirstStart = datestr + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = curBarcode_sTime.AddDays(1).ToString("yyyy-MM-dd") + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            default:
                                break;
                        }
                        //rdr.NextResult(); 
                    }
                }
            }
            else if (Convert.ToInt32(timestr) >= 0 && Convert.ToInt32(timestr) < 80000)        //'00.00 Am - 8.00 Am
            {
                if (Sql.ServerExecute("select * from LineRestTime with(nolock) where line = '" + sLine + "' and (starttime > '200000' or starttime < '080000') order by period", out rdr) == true)
                {
                    while (rdr.Read())
                    {
                        //m = reader["FW_DATA"].ToString();
                        switch (rdr["period"].ToString())
                        {
                            case "15":
                                timeGroup_FreeTimeFirstStart = curBarcode_sTime.AddDays(-1).ToString("yyyy-MM-dd")+" " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstEnd = curBarcode_sTime.AddDays(-1).ToString("yyyy-MM-dd") +" "+ rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeFirstCount = Convert.ToInt16(rdr["Length"].ToString().Trim());
                                break;
                            case "16":
                                timeGroup_EatTimeFirstStart = curBarcode_sTime.AddDays(-1).ToString("yyyy-MM-dd") + " " + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                if (Convert.ToInt32(rdr["endTime"].ToString().Trim()) - Convert.ToInt32(rdr["startTime"].ToString().Trim()) > 0)
                                {
                                    timeGroup_EatTimeFirstEnd = curBarcode_sTime.AddDays(-1).ToString("yyyy-MM-dd") + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);                                    
                                }
                                else
                                {
                                    timeGroup_EatTimeFirstEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeFirstCount = timeGroup_EatTimeFirstCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "17":  // 00:00 夜班第一次吃饭 
                                if (timeGroup_EatTimeFirstStart=="")
                                {
                                    timeGroup_EatTimeFirstStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeFirstEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeFirstCount = timeGroup_EatTimeFirstCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "20": // 3:00夜班第二次休息
                                timeGroup_FreeTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_FreeTimeSecondCount = Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "21": // 4:00夜班早饭
                                timeGroup_EatTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "22": // 5:00夜班早饭
                                if (timeGroup_EatTimeSecondStart == "")
                                {
                                    timeGroup_EatTimeSecondStart = datestr + " " + rdr["startTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["startTime"].ToString().Trim().Substring(rdr["startTime"].ToString().Length - 2, 2);
                                }
                                timeGroup_EatTimeSecondEnd = datestr + " " + rdr[3].ToString().Trim().Substring(0, 2) + ":" + rdr[3].ToString().Trim().Substring(2, 2) + ":" + rdr[3].ToString().Trim().Substring(rdr[3].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            case "23": //6:00夜班早饭
                                //timeGroup_FreeTimeFirstStart = datestr + rdr[2].ToString().Trim().Substring(0, 2) + ":" + rdr[2].ToString().Trim().Substring(2, 2) + ":" + rdr[2].ToString().Trim().Substring(rdr[2].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondEnd = datestr + " " + rdr["endTime"].ToString().Trim().Substring(0, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(2, 2) + ":" + rdr["endTime"].ToString().Trim().Substring(rdr["endTime"].ToString().Length - 2, 2);
                                timeGroup_EatTimeSecondCount = timeGroup_EatTimeSecondCount + Convert.ToInt16(rdr[4].ToString().Trim());
                                break;
                            default:
                                break;
                        }
                        //rdr.NextResult();
                    }
                }
            }
            rdr.Close(); 
        }
        bool isReworkSN(string sSN)
        {
            string sql = string.Empty;
            OleDbDataReader reader;
            bool bErr = new bool();
            string db = string.Empty;

            sql = string.Format("SELECT PRODUCTNAME,SET_SERIAL_NO FROM PRODUCTHISTORY WHERE SET_SERIAL_NO = '" + sSN + "' AND OLDPROCESSOPERATIONNAME ='T300' AND EVENTNAME ='MOVE'");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows==false)
                {
                    return false;
                }
            }
            return true;
        }
        void InsertQty_count()
        {
            string sql = string.Empty;
            string Update_Item = string.Empty;
            string Update_Rate = string.Empty;
            string iPeriod = string.Empty;
            string sDateid = string.Empty;
            string sShift = string.Empty;
    
            string diffqty = string.Empty;
            string sPart_no = string.Empty;
            string sStarttime = string.Empty;
            string sLine = string.Empty;
            string sDate = string.Empty;
            string tDate = string.Empty;
            string Stand_Time = string.Empty;
            SqlDataReader rdr = null;
            GetSqltime();
            curBarcode_sTime = g_dSql_time;
            getShiftPeriod(g_dSql_time, out sDate, out sShift);
            getQtyHour(curLine_MLine, curBarcode_sTime, out Update_Item, out Update_Rate, sShift, out iPeriod);
            getDayTimeStart(g_dSql_time, sShift, out Stand_Time);
            sDateid = curLine_MLine + Convert.ToDateTime(Stand_Time).ToString("yyyyMMdd");
            
            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            if (Sql.ServerExecute("select DATE_ID from QTY_Count with(nolock) where DATE_ID= '" + sDateid + "' and Mline= 'T300'", out rdr) == true)
            {
                rdr.Read();
                if (rdr.HasRows == false)
                {
                    rdr.Close();
                    if (Sql.ServerExecute("insert into QTY_Count(DATE_ID,MLINE) values ('" + sDateid + "','T300')", out rdr) == false)
                    {
                        SetMsg("QTY_Count 数据库插入数据错误", UDF.COLOR.FAIL);
                        return;
                    }
                    rdr.Close();
                }
                else
                { 
                    rdr.Close();
                }
            }
            try
            {
                Sql.ServerExecute("UPDATE QTY_Count SET " + Update_Item + "=" + Update_Item + " + 1   WHERE DATE_ID='" + sDateid + "' and Mline= 'T300'", out rdr);
            }
            catch (Exception ex)
            {
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            rdr.Close(); 

            try
            {
                if (Convert.ToInt16(iPeriod) >= 1 && Convert.ToInt16(iPeriod) <= 12)
                {
                    Sql.ServerExecute("UPDATE QTY_Count SET TOTAL_A= TOTAL_A+1,MODEL_A='" + curBarcode_PartNo.Substring(13, 7) + "' WHERE DATE_ID='" + sDateid + "' and Mline= 'T300'", out rdr);
                }
                else
                {
                    Sql.ServerExecute("UPDATE QTY_Count SET TOTAL_B= TOTAL_B+1,MODEL_B='" + curBarcode_PartNo.Substring(13, 7) + "' WHERE DATE_ID='" + sDateid + "' and Mline= 'T300'", out rdr);
                }
                rdr.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }
        void Mpq(string sSO, string sType, string sPartNo, DateTime sDatetime, string sLine, string sEline)
        {
            string sql = string.Empty;
            SqlDataReader rdr = null;
            SqlDataReader rdr2 = null;
            string sUserModel = string.Empty;
            string sShiftPeriod = string.Empty;
            string sRework = string.Empty;
            string smark = string.Empty;
            string sDate = string.Empty;
            string sHour = string.Empty;
            string sHourid = string.Empty;
            string sDateid = string.Empty;
            string sMonthID = string.Empty;
            string sWeekID = string.Empty;
            string sQuarterID = string.Empty;
            string tempTime = string.Empty;
            int nQty = 0;

            b_changeTime = false;
      
            GetShift(out sShiftPeriod);
            getSOMark(sShiftPeriod, out sDate, out sHour,out smark);
            if  (SDriverX.g_modelInfo.sWord.Substring(0,1)=="R" )
            {
                sRework = "R";
            }
            else
            {
                sRework = "N";
            }
            Sql.DefaultDatabase = Sql.DatabaseOpt.MES;
            Sql.ServerExecute("select * from mpq_new with(nolock) where Dayhour='" + sHour + "' and ELine='" + sEline + "' and  Line='" + sLine + "' and  ShiftAB='" + sShiftPeriod + "' and Station ='T300' order by starttime desc", out rdr);
            rdr.Read();
            if (rdr.HasRows==true)
            {
                if (rdr[3].ToString().Trim() == curBarcode_So)
                {
                    tempTime = rdr[8].ToString().Trim();
                    nQty = Convert.ToInt16(rdr[1].ToString().Trim());
                    nQty = nQty + 1;
                    rdr.Close();
                    sql = "update mpq_new set Quantity='" + nQty + "', Endtime= '" + sDatetime + "' where  starttime='" + tempTime + "' and  so ='" + curBarcode_So + "'  and  partno='" + curBarcode_PartNo + "' and  Line='" + sLine + "'and Station ='T300'";
                    if (Sql.ServerExecute(sql, out rdr2)==false)
                    {
                        SetMsg("mpq_new 更新数据失败！", UDF.COLOR.FAIL);
                        return;
                    }
                    rdr2.Close();
                }
                else
                {
                    try
                    {
                        rdr.Close();
                        b_changeTime = true;
                        GetDateID(sDatetime, out sHourid, out sDateid, out sWeekID, out sMonthID, out sQuarterID);
                        Sql.ServerExecute("Insert mpq_new(Dayhour,Quantity,Line,ELine, PartNo, So, DateID, WeekID, MonthID, QuarterID,starttime,endtime,ShiftAB, Onot, Rework,station,type,Mark) values ( '" + sHourid + "', '1', '" + sLine + "','" + sEline + "','" + sPartNo + "','" + curBarcode_So + "'," +
                            "'" + sDate + "', '" + sWeekID + "','" + sMonthID + "','" + sQuarterID + "','" + sDatetime + "','" + sDatetime + "', '" + sShiftPeriod + "',  '" + smark + "', '" + sRework + "','T300', '" + sType + "','Y')", out rdr2);
                        rdr2.Close();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
            }
            else
            {
                try
                {
                    rdr.Close();
                    b_changeTime = true;
                    GetDateID(sDatetime, out sHourid, out sDateid, out sWeekID, out sMonthID, out sQuarterID);
                    Sql.ServerExecute("Insert mpq_new(Dayhour,Quantity,Line,ELine, PartNo, So, DateID, WeekID, MonthID, QuarterID,starttime,endtime,ShiftAB, Onot, Rework,station,type,Mark) values ( '" + sHourid + "', '1', '" + sLine + "','" + sEline + "','" + sPartNo + "','" + curBarcode_So + "'," +
                        "'" + sDate + "', '" + sWeekID + "','" + sMonthID + "','" + sQuarterID + "','" + sDatetime + "','" + sDatetime + "', '" + sShiftPeriod + "',  '" + smark + "', '" + sRework + "','T300', '" + sType + "','Y')", out rdr2);
                    rdr2.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

            }
            rdr.Close();
        }

        void GetDateID(DateTime sDatetime,out string sHourid,out string sDateid,out string sWeekID,out string sMonthID,out string sQuarterID)
        {
            string sTime = string.Empty;
            string strDate = string.Empty;
            string sWeekID1 = string.Empty;
            string sTemp = string.Empty;
            int iQ = 0;
            DateTime tDate, tDate1;
            sTime = sDatetime.ToString("HH");
            sHourid = sDatetime.ToString("yyyyMMdd")+ sTime;
            if (Convert.ToInt16 (sTime)>=8)
            {
                tDate = sDatetime;
            }
            else
            {
                tDate = Convert.ToDateTime (sDatetime.AddDays(-1).ToString("yyyy-MM-dd"));
            }
            sDateid = tDate.ToString("yyyyMMdd");
            sWeekID = ((tDate.DayOfYear + Convert.ToInt32(Convert.ToDateTime(tDate.ToString("yyyy") + "/01" + "/01").DayOfWeek) - 1) / 7 + 1).ToString();
            if (Convert.ToInt32(tDate.DayOfWeek)+1>=5)
            {
                sWeekID = Convert.ToString(Convert.ToInt16(sWeekID) + 1);
            }

            if (sWeekID.Length >1 )
            {
                sWeekID = sDatetime.ToString("yyyy") + sWeekID;
            }
            else
            {
                sWeekID = sDatetime.ToString("yyyy") + "0" + sWeekID;
            }

            tDate1 = Convert.ToDateTime(sDatetime.AddMonths(1).ToString("yyyy-MM"));
            sWeekID1 = ((tDate1.DayOfYear + Convert.ToInt32(Convert.ToDateTime(tDate1.ToString("yyyy") + "/01" + "/01").DayOfWeek) - 1) / 7 + 1).ToString();
            if (Convert.ToInt32(tDate1.DayOfWeek)+1 >= 5)
            {
                sWeekID1 = Convert.ToString(Convert.ToInt16(sWeekID1) + 1);
            }
            sWeekID1 = tDate1.ToString("yyyy") + sWeekID1;
            if (sWeekID== sWeekID1)
            {
                sMonthID = tDate1.ToString("yyyyMM");
            }
            else
            {
                sMonthID = tDate.ToString("yyyyMM");
            }
            sTemp= sMonthID.Substring(sMonthID.Length - 2, 2);//Right 取2位
            //iQ = Convert.ToInt16(sMonthID.Substring(sMonthID.Length -2),2);  
            iQ = Convert.ToInt16(Convert.ToInt16(sTemp)- 1) / 3;
            iQ = iQ + 1;
            sQuarterID = sMonthID.Substring(0,4).ToString() + iQ.ToString();
        }

        public static int Weekday(DateTime dt, DayOfWeek startOfWeek)
        {
            return (dt.DayOfWeek - startOfWeek + 7) % 7;
        }
        void getShiftPeriod(DateTime sDatetime, out string sDate, out string sShift)
        {
            string sTime = string.Empty;
            string hh = string.Empty;
            string mm = string.Empty;

            sDate =g_dSql_time.ToString("yyyyMMdd");
            sTime = g_dSql_time.ToString("HHmmss");
            hh = g_dSql_time.ToString("HH");
            mm = g_dSql_time.ToString("mm");
            if (Convert.ToInt16(hh) >= 8 && Convert.ToInt16(hh) < 20)
            {
                sShift = "A";
            }
            else
            {
                sShift = "B";
            }
        }

        void getQtyHour(string sLine, DateTime sDatetime, out string Update_Item, out string Update_Rate, string sShiftAB, out string iPeriod)
        {
            string Stand_Time = string.Empty;
            long iHourdiff =0;
            long iiPeriod = 0;

            Update_Item = "";
            Update_Rate = "";
            getDayTimeStart(sDatetime,sShiftAB, out Stand_Time);

            //TimeSpan timeSpan= sDatetime- Convert.ToDateTime (Stand_Time);
            iHourdiff = Convert.ToInt32(DiffMinutes(Convert.ToDateTime(Stand_Time), Convert.ToDateTime(sDatetime)));
            if (iHourdiff<0)
            {
                if (sShiftAB=="A")
                {
                    Update_Item = "NO1_QTY";
                    Update_Rate = "NO1_PF";
                    iiPeriod = 1;
                }
                else
                { 
                    Update_Item = "NO13_QTY";
                    Update_Rate = "NO13_PF";
                    iiPeriod = 13;
                }
            }
            else if (iHourdiff < 60)   // '8:00~8:59
            {
                Update_Item = "NO1_QTY";
                Update_Rate = "NO1_PF";
                iiPeriod = 1;
            }
            else if (iHourdiff < 120 && iHourdiff>=60)  //9:00~09:59
            {
                Update_Item = "NO2_QTY";
                Update_Rate = "NO2_PF";
                iiPeriod = 2;
            }
            else if (iHourdiff < 180 && iHourdiff >=120)  //10:00~10:59
            {
                Update_Item = "NO3_QTY";
                Update_Rate = "NO3_PF";
                iiPeriod = 3;
            }
            else if (iHourdiff < 240 && iHourdiff >=180)  // 10:00~11:59
            {
                Update_Item = "NO4_QTY";
                Update_Rate = "NO4_PF";
                iiPeriod = 4;
            }
            else if (iHourdiff < 300 && iHourdiff >=240)  // 12:00~12:59
            {
                Update_Item = "NO5_QTY";
                Update_Rate = "NO5_PF";
                iiPeriod = 5;
            }
            else if (iHourdiff < 360 && iHourdiff >=300)  // 13:00~13:59
            {
                Update_Item = "NO6_QTY";
                Update_Rate = "NO6_PF";
                iiPeriod = 6;
            }
            else if (iHourdiff < 420 && iHourdiff >=360)  // 14:00~14:59
            {
                Update_Item = "NO7_QTY";
                Update_Rate = "NO7_PF";
                iiPeriod = 7;
            }
            else if (iHourdiff < 480 && iHourdiff >=420)  // 15:00~15:59
            {
                Update_Item = "NO8_QTY";
                Update_Rate = "NO8_PF";
                iiPeriod = 8;
            }
            else if (iHourdiff < 540 && iHourdiff >=480)  // 16:00~16:59
            {
                Update_Item = "NO9_QTY";
                Update_Rate = "NO9_PF";
                iiPeriod = 9;
            }
            else if (iHourdiff < 600 && iHourdiff >=540)  // 17:00~17:59
            {
                Update_Item = "NO10_QTY";
                Update_Rate = "NO10_PF";
                iiPeriod = 10;
            }
            else if (iHourdiff < 660 && iHourdiff >=600)  // 18:00~18:59
            {
                Update_Item = "NO11_QTY";
                Update_Rate = "NO11_PF";
                iiPeriod = 11;
            }
            else if (iHourdiff < 720 && iHourdiff >=660)   //19:00~19:59
            {
                Update_Item = "NO12_QTY";
                Update_Rate = "NO12_PF";
                iiPeriod = 12;
            }
            else if (iHourdiff < 780 && iHourdiff >=720)  //  20:00~20:59
            {
                if (sShiftAB == "A")
                {
                    Update_Item = "NO12_QTY";
                    Update_Rate = "NO12_PF";
                    iiPeriod = 12;
                }
                else
                {
                    Update_Item = "NO13_QTY";
                    Update_Rate = "NO13_PF";
                    iiPeriod = 13;
                }
            }
            else if (iHourdiff < 840 && iHourdiff >=780)  //  21:00~21:59
            {
                if (sShiftAB == "A")
                {
                    Update_Item = "NO12_QTY";
                    Update_Rate = "NO12_PF";
                    iiPeriod = 12;
                }
                else
                {
                    Update_Item = "NO14_QTY";
                    Update_Rate = "NO14_PF";
                    iiPeriod = 14;
                }
            }
            else if (iHourdiff < 900 && iHourdiff >=840)  //  22:00~22:59
            {
                if (sShiftAB == "A")
                {
                    Update_Item = "NO12_QTY";
                    Update_Rate = "NO12_PF";
                    iiPeriod = 12;
                }
                else
                {
                    Update_Item = "NO15_QTY";
                    Update_Rate = "NO15_PF";
                    iiPeriod = 15;
                }
            }
            else if (iHourdiff < 960 && iHourdiff >=900)  //  23:00~23:59
            {
                if (sShiftAB == "A")
                {
                    Update_Item = "NO12_QTY";
                    Update_Rate = "NO12_PF";
                    iiPeriod = 12;
                }
                else
                {
                    Update_Item = "NO16_QTY";
                    Update_Rate = "NO16_PF";
                    iiPeriod = 16;
                }
            }
            else if (iHourdiff < 1020 && iHourdiff >=960)   // 00:00~00:59
            {
                Update_Item = "NO17_QTY";
                Update_Rate = "NO17_PF";
                iiPeriod = 17;
            }
            else if (iHourdiff < 1080 && iHourdiff >=1020)   // 01:00~01:59
            {
                Update_Item = "NO18_QTY";
                Update_Rate = "NO18_PF";
                iiPeriod = 18;
            }
            else if (iHourdiff < 1140 && iHourdiff >=1080)   // 02:00~02:59
            {
                Update_Item = "NO19_QTY";
                Update_Rate = "NO19_PF";
                iiPeriod = 19;
            }
            else if (iHourdiff < 1200 && iHourdiff >=1140)   // 03:00~03:59
            {
                Update_Item = "NO20_QTY";
                Update_Rate = "NO20_PF";
                iiPeriod = 20;
            }
            else if (iHourdiff < 1260 && iHourdiff >=1200)   // 04:00~04:59
            {
                Update_Item = "NO21_QTY";
                Update_Rate = "NO21_PF";
                iiPeriod = 21;
            }
            else if (iHourdiff < 1320 && iHourdiff >=1260)   // 05:00~05:59
            {
                Update_Item = "NO22_QTY";
                Update_Rate = "NO22_PF";
                iiPeriod =22;
            }
            else if (iHourdiff < 1380 && iHourdiff >=1320)   // 06:00~06:59
            {
                Update_Item = "NO23_QTY";
                Update_Rate = "NO23_PF";
                iiPeriod = 23;
            }
            else if (iHourdiff < 1440 && iHourdiff >=1380)   // 07:00~07:59
            {
                Update_Item = "NO24_QTY";
                Update_Rate = "NO24_PF";
                iiPeriod = 24;
            }
            else if (iHourdiff > 1440)
            {
                Update_Item = "NO24_QTY";
                Update_Rate = "NO24_PF";
                iiPeriod = 24;
            }
            iPeriod = Convert.ToString (iiPeriod);
        }
        void getDayTimeStart(DateTime sDatetime,string sShiftAB,out string Stand_Time)
        {
            string sDate = string.Empty;
            string sHour = string.Empty;
            sHour = sDatetime.ToString("HH");
            if (Convert.ToInt16(sHour)>=0 && Convert.ToInt16(sHour) <8)
            {
                if  (sShiftAB=="A")
                {
                    sDate = sDatetime.ToString("yyyy-MM-dd") + " 08:00:00";
                }
                else
                {
                    sDate = sDatetime.AddDays(-1).ToString("yyyy-MM-dd") + " 08:00:00";
                }
            }
            else if (Convert.ToInt16(sHour) >= 8 && Convert.ToInt16(sHour) < 20)
            {
                if (sShiftAB == "B")
                {
                    if (Convert.ToInt16(sHour)<=12)
                    {
                        sDate = sDatetime.AddDays(-1).ToString("yyyy-MM-dd") + " 08:00:00";
                    }
                    else
                    {
                        sDate = sDatetime.ToString("yyyy-MM-dd") + " 08:00:00";
                    }
                }
                else
                {
                    sDate = sDatetime.ToString("yyyy-MM-dd") + " 08:00:00";
                }
            }
            else
            {
                sDate = sDatetime.ToString("yyyy-MM-dd") + " 08:00:00";
            }
            Stand_Time = sDate;
        }
        void GetShift(out string shift)
        {
            string sDatetime = string.Empty;
            string sDate = string.Empty;
            string iHour = string.Empty;
            GetSqltime();
            iHour = g_dSql_time.ToString("HH");
            if  (Convert.ToInt16(iHour) >= 8 && Convert.ToInt16(iHour) < 20)
            {
                shift = "A";
                sDate = g_dSql_time.ToString("yyyyMMdd");
            }
            else
            {
                shift = "B";
            }
        }
        void getSOMark(string sShift, out string sDate, out string sHour,out string smark)
        {
            DateTime sDatetime;
            string sCurDate = string.Empty;
            string sNormalShift = string.Empty;
            string iHour = string.Empty;
            sDatetime = curBarcode_sTime;
            sCurDate = sDatetime.ToString("yyyyMMdd");
            iHour = sDatetime.ToString("HH");
            if (sShift=="A")
            {
                if (Convert.ToInt16(iHour)>=0 && Convert.ToInt16(iHour) <17)
                {
                    smark = "ON";
                }
                else
                {
                    smark = "OFF";
                }
                sDate = sDatetime.ToString("yyyyMMdd");
            }
            else
            {
                if (Convert.ToInt16(iHour) >= 0 && Convert.ToInt16(iHour) < 5)
                {
                    smark = "ON";
                    sDate = sDatetime.AddDays(-1).ToString("yyyyMMdd");
                }
                else
                {
                    if (Convert.ToInt16(iHour) >= 5 && Convert.ToInt16(iHour) < 17)
                    {
                        smark = "OFF";
                        sDate = sDatetime.AddDays(-1).ToString("yyyyMMdd");
                    }
                    else
                    {
                        smark = "ON";
                        sDate = sDatetime.ToString("yyyyMMdd");
                    }
                }
            }
            iHour = sDatetime.ToString("HH");
            sHour = sCurDate + iHour;
        }


        private void ShowTip(uint index, bool mode)
        {
            //uint num = 0u;
            //num |= (index & 15u) << 4;
            //num |= (mode ? 1u : 0u);
            //if (FormMain.IsWindow(FormMain.g_msgTipHwnd))
            //{
            //    FormMain.PostMessage(IntPtr(FormMain.g_msgTipHwnd), 1025u, num, 0u);
            //}
        }
        //==================================
        //no use
        private void FormMain_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F4)
            {
                // 這裡就是「按下 F4」時要做的事情
                savelogs("F4 被按下 (KeyDown)");
            }
            if(e.KeyCode == Keys.Escape)
            {
                savelogs("Esc 被按下  (KeyDown)");
            }
        }
        //no use
        private void FormMain_KeyUp(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F4)
            {
                // 這裡就是「放開 F4」時要做的事情
                savelogs("F4 放開 (KeyUp)");
                //this.Enabled = false;
                LockAllControls(true);
                //CallBack_F4();

                for (int cntTest = 0; cntTest<15; cntTest++)
                {
                    SetMsgCntA1T5App("cntTest = " + cntTest, UDF.COLOR.WORK);
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(1000);
                }
                // this.Enabled = true;
                LockAllControls(false);
            }
            if (e.KeyCode == Keys.Escape)
            {
                savelogs("Esc 放開 (KeyUp)");
                 CallBack_Esc();
            }
        }

        private void LockAllControls(bool isLock)
        {
            foreach (Control ctrl in this.Controls)
            {
                try
                {
                    ctrl.Enabled = !isLock;
                }
                catch(Exception ex)
                {

                }
            }
        }
        //=============
#if false //(debug)
        public void CallBack_F4()
        {
            string sn;
            
            LockAllControls(true);
            sn = textBoxSn.Text;
            for (int cntTest = 0; cntTest < 15; cntTest++)
            {
                SetMsgCntA1T5App("cntTest = " + cntTest, UDF.COLOR.WORK);
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(1000);
            }
            LockAllControls(false);//unlock
            //=====
            //2024/12/21 add 
            textBoxSn.Text = "";//clear
           // textBoxSn.Text = "";//clear

            //=====
        }
#else
        public void CallBack_F4()//@@@
        {
            //add by thai 20241222 for control F4 test start
            if (isProcessing == false)
            {
                isProcessing = true;
                int i = 0;
                //this.pictureBoxStateLogo.Image = Resources.busy;
                this.labelMsgtip.BackColor = Color.FromArgb(255, 192, 128);
                this.labelMsgtip.Text = "Read SN...";
            ReRead:
                string ack = string.Empty;
                string ack2 = string.Empty;
                this.RunAdbCmd("adb devices", out ack, 0);

                //exit BURNIN
                // RunAdbCmd("adb shell am startservice -n com.amtran.factory/.FactoryService --es Action SetBurningMode --ez setMode 0", out ack);

                if (this.ResultCheck(ack, "(?<=List of devices attached.*?\\r\\n)([@ : # _ a-z A-Z 0-9 /-]){1,}(?=\\tdevice)"))
                {
                    this.labelMsgtip.BackColor = Color.FromArgb(136, 255, 136);
                    this.labelMsgtip.Text = "Read SN OK";
                    if (ResultPick(ack, "(?<=List of devices attached.*?\\r\\n)([@ : # _ a-z A-Z 0-9 /-]){1,}(?=\\tdevice)", out ack2) == true)
                    {
                        textBoxSn.Text = "";//clear
                        textBoxSn.Text = ack2;
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(500);
                    }
                    savelogs("CallBack_F4-textBoxSn_KeyPress");

                    //Edradour_SetBurnInOff();

                    textBoxSn_KeyPress(null, new KeyPressEventArgs((char)13));
                    LockAllControls(false);//unlock
                    isProcessing = false;
                    // 停止計時
                    //stopwatchF4.Stop();

                    //this.bCmdItemFlag = true;
                }
                else
                {
                    i++;
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(500);
                    this.labelMsgtip.Text = "Read SN..." + i;
                    if (i < 30) goto ReRead;
                    this.labelMsgtip.BackColor = Color.FromArgb(255, 136, 136);
                    this.labelMsgtip.Text = "Read FAIL...";
                    //this.ShowTip(0u, true);
                }
                //add by thai 20241222 for control F4
                isProcessing = false;
            }
            
        }
#endif
        public void CallBack_Esc()
        {
            LockAllControls(false);//unlock
            isProcessing = false;
            //Application.Exit();
            Close();
            Process.GetCurrentProcess().Kill();
        }


        

        private void button5_Click(object sender, EventArgs e)
        {
            //string AP_lpClassName = ReadIniFile("TEST", "AP_ClassName", GlobalConfig.sIniPath);
            //string AP_lpWindowName = ReadIniFile("TEST", "AP_WindowName", GlobalConfig.sIniPath);
            string sn = "11111";
            bool SendReturnKey = false;

            string AP_lpClassName = "WindowsForms10.Window.8.app.0.213697a_r6_ad1";
            string AP_lpWindowName = "Report File Name";
            g_pMainHwnd2 = FindWindow(AP_lpClassName, AP_lpWindowName);
            if (g_pMainHwnd2 == 0)
            {
                SetMsg("AP Program input sn  not found", UDFs.UDF.COLOR.FAIL);
                return;
            }
            int hWndX2 = 0;
            hWndX2 = FindControl(g_pMainHwnd2, "WindowsForms10.EDIT.app.0.213697a_r6_ad1", 1);
            if (hWndX2 == 0)
            {
                SetMsg("AP程式按钮未显示，请点击", UDFs.UDF.COLOR.FAIL);
                return;
            }
            SetControlTextForInput(hWndX2, sn, SendReturnKey);
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(100);
            PostMessage(hWndX2, VM_KEYDOWN, VK_RETURN, 0);
            //// 将窗口前置
            //SetForegroundWindow((IntPtr)2885566);
            //// 等待一段时间确保窗口已激活
            //Thread.Sleep(1000);
            //// 获取窗口位置
            //RECT rect2;
            //GetWindowRect((IntPtr)2885566, out rect2);
            //// 计算相对坐标(460, 318)
            //int x = rect2.Left + 35;
            //int y = rect2.Top + 145;
            //// 模拟鼠标点击 按钮
            //ClickLeftMouse(x, y);

            //SetMsg("AP TEST START..", UDFs.UDF.COLOR.WORK2);
            //MessageBox.Show("如果AP 显示PASS 请按确认键");
            //int hWndX3 = 0;
            //AP_lpClassName = "WindowsForms10.Window.8.app.0.213697a_r6_ad1";
            //AP_lpWindowName = "Sequence";
            //g_pMainHwnd2 = FindWindow(AP_lpClassName, AP_lpWindowName);
            //if (g_pMainHwnd2 == 0)
            //{
            //    SetMsg("AP PASS 窗体未找到", UDFs.UDF.COLOR.FAIL);
            //    return;
            //}
            //hWndX3 = FindControl(g_pMainHwnd2, "WindowsForms10.BUTTON.app.0.213697a_r6_ad1", 1);
            //if (hWndX3==0)
            //{
            //    MessageBox.Show("AP PASS 窗体OK按钮未找到");
            //}
            //System.Threading.Thread.Sleep(1000);
            //ControlClick(hWndX3);
            //System.Threading.Thread.Sleep(500);
            //ControlClick(hWndX3);
        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void textBoxPn_TextChanged(object sender, EventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void textResult_TextChanged(object sender, EventArgs e)
        {

        }

        private void ApOutputFormatBtn_Click(object sender, EventArgs e)
        {


            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");

            //bool boolShutter1 = shutterRotaionAngle(@"D:\Dixie AV bar test\Shutter_1\record_shutter1_on.txt");
            //bool boolShutter2 = shutterRotaionAngle(@"D:\Dixie AV bar test\Shutter_2\record_shutter2_on.txt");

            string msgg = "";



            savelogs("[Test item name] :  apOutputDataFormat");
            if (apOutputDataFormatKeyWordExcel() == false)
            {
                msgg = "[A20N16]ap output data format fail-" + errotStatus;
                SetMsg("[A20N16]ap output data format fail-" + errotStatus, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else 
            {
                savelogs("[Test item name] :  apOutputDataFormat/PASS");
            }
            //======
            savelogs("[Test item name] : detectLostDataFrequency ");
            if (detectLostDataFrequency(SDriverX.g_modelInfo.sSn) == false)
             {
                msgg = "[A20N11]" + errotStatus;
                SetMsg("[A20N11]" + errotStatus, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else 
            {
                savelogs("[Test item name] : detectLostDataFrequency /PASS");
            }
            //====
            /*
           savelogs("[Test item name] : shutterRotaionAngle ");

            if (boolShutter1 == false ||
                     boolShutter2 == false
                )   
            {
                boolValue = false;
                if (boolShutter1 == false)
                {
                 
                    if (boolShutter2 == false)
                    {
                        SetMsg("[A20N13] shutter1 && shutter2 rotate angle all fail", UDFs.UDF.COLOR.FAIL);
                        msgg = "[A20N13] shutter1 && shutter2 rotate angle all fail";
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        return;
                    }
                    SetMsg("[A20N13] shutter1 rotate angle fail", UDFs.UDF.COLOR.FAIL);
                    msgg = "[A20N13] shutter1 rotate angle fail";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
                if (boolShutter2 == false)
                {

                   
                    if (boolShutter1 == false)
                    {
                        SetMsg("[A20N13] shutter1 && shutter2 rotate angle all fail", UDFs.UDF.COLOR.FAIL);
                        msgg = "[A20N13] shutter1 && shutter2 rotate angle all fail";
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        return;
                    }
                    SetMsg("[A20N13] shutter2 rotate angle fail", UDFs.UDF.COLOR.FAIL);
                    msgg = "[A20N13] shutter2 rotate angle fail";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
               
            }
            */
            //=====================
            /*
            savelogs("[Test item name] : fpsTxtValueCheck ");
            if (fpsTxtValueCheck(@"D:\Dixie AV bar test\Tonal\fps.txt") == false)
            {
                SetMsg("[A20N12] fpsTxtValueCheck fail", UDFs.UDF.COLOR.FAIL);
                boolValue = false;
                msgg = "[A20N12] fpsTxtValueCheck fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
            }
            else
            {
                savelogs("[Test item name] : fpsTxtValueCheck /PASS");
            }
            */
            /*
            if (boolShutter1 == true && boolShutter2 == true)
            {

                //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
                string filePath = @"D:\Dixie AV bar test\Shutter_1\record_shutter1_on.txt";

                if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
                {
                    //MessageBox.Show("record_shutter1_on.txt not find");
                    SetMsg("[A20N13] record_shutter1_on.txt not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                    msgg = "[A20N13] record_shutter1_on.txt not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    // return false;
                }
                else
                {
                    // 使用方法
                    string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_1\" + SDriverX.g_modelInfo.sSn + "_A1-MIC_" + "_" + sYMD + "_" + sHour + "record_shutter1_on.txt";
                    UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);
                }

                string filePath2 = @"D:\Dixie AV bar test\Shutter_2\record_shutter2_on.txt";
                if (System.IO.File.Exists(filePath2) == false)//查看文件是否存在
                {
                    // MessageBox.Show("record_shutter2_on.txt not find");
                    SetMsg("[A20N13] record_shutter2_on.txt not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                    msgg = "[A20N13] record_shutter2_on.txt not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    // return false;
                }
                else
                {
                    // 使用方法
                    string ftpUrl2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-A1-MIC\Shutter_2\" + SDriverX.g_modelInfo.sSn + "_A1-MIC_" + sYMD + "_" + sHour + "record_shutter2_on.txt";
                    UploadFile(ftpUrl2, filePath2, ftpUsername, ftpPassword);
                }

                if (UploadFile_boolValue == false)
                {
                    SetMsg("[A20N13] UploadFile fail", UDF.COLOR.FAIL);
                    boolValue = false;
                    msgg = "[A20N13] UploadFile fail";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }

            }
            else 
            {
                savelogs("[Test item name] : shutterRotaionAngle /PASS");
            }
            */


        }

        private void CkOutputFormatBtn_Click(object sender, EventArgs e)
        {

            DateTime tDate = DateTime.Now;
            string sYMD = tDate.ToString("yyyyMMdd");
            string sHour = tDate.ToString("HHmmss");


            bool boolShutter1 = shutterRotaionAngle(@"D:\Dixie_8L\Shutter_1\record_shutter1_on.txt");
            bool boolShutter2 = shutterRotaionAngle(@"D:\Dixie_8L\Shutter_2\record_shutter2_on.txt");

            string msgg = "";
            //soundcheck data

            savelogs("[Test item name] : scOutputDataFormat ");
            if (scOutputDataFormatKeyWordExcel() == false)
            {
                SetMsg("[A21N18]soundcheck output data format fail", UDFs.UDF.COLOR.FAIL);
                boolValue = false;
                msgg = "[A21N18]soundcheck output data format fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
            }
            else 
            {
                savelogs("[Test item name] : scOutputDataFormat/PASS");
            }
#if false
            if (detectLostDataFrequencySoundcheck(SDriverX.g_modelInfo.sSn) == false)
            {
                msgg = "[A21N24]" + errotStatus;
                SetMsg("[A21N24]" + errotStatus, UDFs.UDF.COLOR.FAIL);
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                savelogs("[Test item name] : detectLostDataFrequencySoundcheck /PASS");
            }
#endif
            //@@@@@ todo
            /*
            if (GlobalConfig.T5RemoveApPhase == 0)//0 non remove
            {
              
                APscOutputDataFormatKeyWordExcel();
                if (strApx500PassFail.Equals("F"))
                {

                    msgg = "[A21N25]ap phase fail-" + errotStatus;
                    SetMsg("[A21N25]ap phase fail-" + errotStatus, UDFs.UDF.COLOR.FAIL);
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    boolValue = false;
                }
            }*/
            //=============
            savelogs("[Test item name] : shutterRotaionAngle ");
            if (boolShutter1 == false || boolShutter2 == false)
            {
                boolValue = false;
                if (boolShutter1 == false)
                {

                    if (boolShutter2 == false)
                    {
                        SetMsg("[A21N13] shutter1 && shutter2 rotate angle all fail", UDFs.UDF.COLOR.FAIL);
                        msgg = "[A21N13] shutter1 && shutter2 rotate angle all fail";
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        return;
                    }
                    SetMsg("[A21N13] shutter1 rotate angle fail", UDFs.UDF.COLOR.FAIL);
                    msgg = "[A21N13] shutter1 rotate angle fail";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
                if (boolShutter2 == false)
                {


                    if (boolShutter1 == false)
                    {
                        SetMsg("[A21N13] shutter1 && shutter2 rotate angle all fail", UDFs.UDF.COLOR.FAIL);
                         msgg = "[A21N13] shutter1 && shutter2 rotate angle all fail";
                        str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                        return;
                    }
                    SetMsg("[A21N13] shutter2 rotate angle fail", UDFs.UDF.COLOR.FAIL);
                     msgg = "[A21N13] shutter2 rotate angle fail";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
                //--------------------------
            }
            //======
            savelogs("[Test item name] : fpsTxtValueCheck ");
            if (fpsTxtValueCheck(@"D:\Dixie_8L\Tonal_noise\fps.txt") == false)//TO check path
            {
                SetMsg("[A21N15] fpsTxtValueCheck fail", UDFs.UDF.COLOR.FAIL);
                 msgg = "[A21N15] fpsTxtValueCheck fail";
                str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                boolValue = false;
            }
            else
            {
                savelogs("[Test item name] : fpsTxtValueCheck/PASS");
            }
            //============
            if (boolShutter1 == true && boolShutter2 == true)
            {
                //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
                string filePath = @"D:\Dixie_8L\Shutter_1\record_shutter1_on.txt";

                if (System.IO.File.Exists(filePath) == false)//查看文件是否存在
                {
                    // MessageBox.Show("record_shutter1_on.txt not find");
                    SetMsg("[A21N13] record_shutter1_on.txt not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                     msgg = "[A21N13] record_shutter1_on.txt not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    // return false;
                }
                else
                {
                    // 使用方法
                    string ftpUrl = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "record_shutter1_on.txt";
                    UploadFile(ftpUrl, filePath, ftpUsername, ftpPassword);
                }
                if (UploadFile_boolValue == false)
                {
                    msgg = "[A21N13] UploadFile fail - shutterRotaionAngle";
                    SetMsg(msgg, UDF.COLOR.FAIL);
                    boolValue = false;   
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

                    savelogs(strUploadFileErrMsg);
                }

                //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
                string filePath2 = @"D:\Dixie_8L\Shutter_2\record_shutter2_on.txt";

                if (System.IO.File.Exists(filePath2) == false)//查看文件是否存在
                {
                    // MessageBox.Show("record_shutter2_on.txt not find");
                    SetMsg("[A21N13] record_shutter2_on.txt not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                     msgg = "[A21N13] record_shutter2_on.txt not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    // return false;
                }
                else
                {
                    // 使用方法
                    string ftpUrl2 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "record_shutter2_on.txt";
                    UploadFile(ftpUrl2, filePath2, ftpUsername, ftpPassword);
                }
                if (UploadFile_boolValue == false)
                {
                    msgg = "[A21N13] UploadFile fail - shutterRotaionAngle";
                    SetMsg(msgg, UDF.COLOR.FAIL);
                    boolValue = false;
                     
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

                    savelogs(strUploadFileErrMsg);
                }
                //========================
                //2024/09/27  add upload Shutter_1.wav/Shutter_2.wav/tonal.wav    
                //(3)
                //文件路径，AppDomain.CurrentDomain.BaseDirectory为程序所在位置,data.txt为查找的目标文件
                string filePath3 = @"D:\Dixie_8L\Shutter_1\Shutter_1.wav";

                if (System.IO.File.Exists(filePath3) == false)//查看文件是否存在
                {
                    // MessageBox.Show("Shutter_1.wav not find");
                    SetMsg("[A21N9] Shutter_1.wav not find", UDFs.UDF.COLOR.FAIL);
                     msgg = "[A21N9] Shutter_1.wav not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                    boolValue = false;
                    // return false;
                }
                else
                {
                    // 使用方法
                    string ftpUrl3 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_1\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "Shutter_1.wav";
                    UploadFile(ftpUrl3, filePath3, ftpUsername, ftpPassword);
                }
                if (UploadFile_boolValue == false)
                {
                    msgg = "[A21N9] UploadFile fail - check_soundcheck_Shutter_1_wav_data";
                    SetMsg(msgg, UDF.COLOR.FAIL);
                    boolValue = false;   
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

                    savelogs(strUploadFileErrMsg);
                }
                //(4)
                string filePath4 = @"D:\Dixie_8L\Shutter_2\Shutter_2.wav";

                if (System.IO.File.Exists(filePath4) == false)//查看文件是否存在
                {
                    //MessageBox.Show("Shutter_2.wav not find");
                    SetMsg("[A21N10] Shutter_2.wav not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                    // return false;
                     msgg = "[A21N10] Shutter_2.wav not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
                else
                {
                    // 使用方法
                    string ftpUrl4 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Shutter_2\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "Shutter_2.wav";
                    UploadFile(ftpUrl4, filePath4, ftpUsername, ftpPassword);
                }
                if (UploadFile_boolValue == false)
                {
                    msgg = "[A21N10] UploadFile fail - check_soundcheck_Shutter_2_wav_data";
                    SetMsg(msgg, UDF.COLOR.FAIL);
                    boolValue = false;
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

                    savelogs(strUploadFileErrMsg);
                }
                //(5)
                string filePath5 = @"D:\Dixie_8L\Tonal_noise\tonal.wav";

                if (System.IO.File.Exists(filePath5) == false)//查看文件是否存在
                {
                    // MessageBox.Show("tonal.wav not find");
                    SetMsg("[A21N8] tonal.wav not find", UDFs.UDF.COLOR.FAIL);
                    boolValue = false;
                    // return false;
                     msgg = "[A21N8] tonal.wav not find";
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";
                }
                else
                {
                    // 使用方法
                    string ftpUrl5 = @"\\10.2.100.73\Logi\Logi_data\DIXIE-T5-AUT\Tonal_noise\" + SDriverX.g_modelInfo.sSn + "_T5-AUT_" + sYMD + "_" + sHour + "tonal.wav";
                    UploadFile(ftpUrl5, filePath5, ftpUsername, ftpPassword);
                }

                if (UploadFile_boolValue == false)
                {
                    msgg = "[A21N8] UploadFile fail - check_soundcheck_Tonal_noise_wav_data";
                    SetMsg(msgg, UDF.COLOR.FAIL);
                    boolValue = false;
                    str_boolValue = str_boolValue.Contains("xxx") ? str_boolValue : msgg + "xxx";

                    savelogs(strUploadFileErrMsg);
                }

            }
            else 
            {
                savelogs("[Test item name] : shutterRotaionAngle /PASS");
            }

         
 
        }

        private void labelMsgtip_Click(object sender, EventArgs e)
        {

        }
    }
}
