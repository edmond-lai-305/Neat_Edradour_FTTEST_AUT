using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;

using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Runtime.InteropServices;//导入dll
using System.IO;

namespace 读写Excel
{
    public partial class Form1 : Form
    {
        int timer1counter = 3;
  
        string Public_Path = Application.StartupPath + @"\126";
        string myFilePath = "";
        
        string str;
        Excel.Worksheet xSheet;
        Excel.Application xApp;
        Excel.Workbook xBook;
        Excel.Range xRange;
        public Form1()
        {
            InitializeComponent();
            AddNullDataToForm();
        }

        #region "向表格中添加数据"
        int dataGridView1_RowCount = 0;
        private void AddDatatoForm(double Voltage, double Current, double time)
        {
            if (dataGridView1_RowCount <= 10)
            {
                dataGridView1.Rows[dataGridView1_RowCount].Cells[0].Value = dataGridView1_RowCount + 1;
                dataGridView1.Rows[dataGridView1_RowCount].Cells[1].Value = Voltage;
                dataGridView1.Rows[dataGridView1_RowCount].Cells[2].Value = Current;
                dataGridView1.Rows[dataGridView1_RowCount].Cells[3].Value = "      " + time.ToString() + "      ";
                dataGridView1.AllowUserToAddRows = false;
                dataGridView1.FirstDisplayedScrollingRowIndex = dataGridView1_RowCount;
                dataGridView1_RowCount = dataGridView1_RowCount + 1;
            }
            else
            {
                int index = dataGridView1.Rows.Add();
                dataGridView1.Rows[index].Cells[0].Value = (index + 1);
                dataGridView1.Rows[index].Cells[1].Value = Voltage;
                dataGridView1.Rows[index].Cells[2].Value = Current;
                dataGridView1.Rows[index].Cells[3].Value = "      " + time.ToString() + "      ";
                dataGridView1.AllowUserToAddRows = false;
                dataGridView1.FirstDisplayedScrollingRowIndex = index;
            }
        }

        private void AddNullDataToForm()
        {
            dataGridView1.AllowUserToAddRows = false;
            for (int i = 0; i <= 10; i++)
            {
                dataGridView1.Rows.Add();
                dataGridView1.Rows[i].Cells[3].Value = "             ";
            }
        }

        #endregion

        #region "从Excel中获取数据"
        private void GetDataFromExcel()
        {
            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                String sConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;" + "Data Source=" + openFileDialog1.FileName + ";" +
                "Extended Properties='Excel 8.0;HDR=Yes;IMEX=2'";
                /********************************************************************
                 * 连接字符串：Provider=Microsoft.Jet.OLEDB.4.0;Data Source=d:\test.xls;Extended Properties='Excel 8.0;HDR=Yes;IMEX=1;'
                 * provider：表示提供程序名称
                 * Data Source：这里填写Excel文件的路径
                 * Extended Properties：设置Excel的特殊属性
                 * Extended Properties 取值：
                 * Excel 8.0 针对Excel2000及以上版本，Excel5.0 针对Excel97。
                 * HDR=Yes 表示第一行包含列名,在计算行数时就不包含第一行
                 * IMEX 0:导入模式,1:导出模式:2混合模式
                 * 
                 * 
                 * string strConn = "Provider=Microsoft.Jet.OLEDB.4.0;" + "Data Source=" + Path + ";" + "Extended Properties=Excel 8.0;";
                 * //string strCon = "Provider=Microsoft.Jet.OleDb.4.0;" + "data source=" +Path+ ";Extended Properties='Excel 8.0; HDR=Yes; IMEX=1'"; 
                 * //此连接只能操作Excel2007之前(.xls)文件
                 * string strCon = "Provider=Microsoft.Ace.OleDb.12.0;" + "data source=" + Path + ";Extended Properties='Excel 12.0; HDR=No; IMEX=0'"; 
                 * //此连接可以操作.xls与.xlsx文件 (支持Excel2003 和 Excel2007 的连接字符串)
                 * 
                 * *******************************************************************/

                //实例化一个Oledbconnection类(实现了IDisposable,要using)
                using (OleDbConnection ole_conn = new OleDbConnection(sConnectionString))
                {
                    ole_conn.Open();
                    using (OleDbCommand ole_cmd = ole_conn.CreateCommand())
                    {
                        //类似SQL的查询语句这个[Sheet1$对应Excel文件中的一个工作表]
                        ole_cmd.CommandText = "select * from [Sheet1$]";
                        OleDbDataAdapter adapter = new OleDbDataAdapter(ole_cmd);
                        DataSet ds = new DataSet();
                        adapter.Fill(ds, "Sheet1");
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            string Voltage = ds.Tables[0].Rows[i]["电压"].ToString();
                            string Current = ds.Tables[0].Rows[i]["电流"].ToString();
                            string Time = ds.Tables[0].Rows[i]["时间"].ToString();

                            AddDatatoForm(double.Parse(Voltage), double.Parse(Current), double.Parse(Time));
                        }
                    }
                }
            }
        }
        #endregion

        #region "插入数据到Excel"
        private void InsertDataToExcel()
        {
            Program.DataGridViewContent DGridContent = new Program.DataGridViewContent();
            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                String sConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;" + "Data Source=" + openFileDialog1.FileName + ";" +
                "Extended Properties=Excel 8.0;";
                //实例化一个Oledbconnection类(实现了IDisposable,要using)
                using (OleDbConnection ole_conn = new OleDbConnection(sConnectionString))
                {
                    ole_conn.Open();
                    using (OleDbCommand ole_cmd = ole_conn.CreateCommand())
                    {
                        DGridContent.DataGridViewNum = (dataGridView1_RowCount + 1).ToString();
                        DGridContent.DataGridViewVoltage = dataGridView1.Rows[0].Cells[1].Value.ToString();
                        DGridContent.DataGridViewCurrent = dataGridView1.Rows[0].Cells[2].Value.ToString();
                        DGridContent.DataGridViewTime = dataGridView1.Rows[0].Cells[3].Value.ToString();
                        string command = "";
                        command=command+"insert into [Sheet1$](序号,电压,电流,时间)values(";
                        command=command+DGridContent.DataGridViewNum+","+ DGridContent.DataGridViewVoltage+","+DGridContent.DataGridViewCurrent+","+DGridContent.DataGridViewTime+")";
                        ole_cmd.CommandText = command;
                        ole_cmd.ExecuteNonQuery();
                        MessageBox.Show("数据插入成功......");
                    }
                }
            }
        }
        #endregion

        private void 读取Excel_Click(object sender, EventArgs e)
        {
            GetDataFromExcel();
        }

        private void 保存到Excel_Click(object sender, EventArgs e)
        {
            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {
                myFilePath = saveFileDialog1.FileName;
            }
        }

        private void 插入数据到Excel_Click(object sender, EventArgs e)
        {
            InsertDataToExcel();
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            timer1counter = timer1counter + 1;
            textBox1.Text = timer1counter.ToString();
            writeExcel(timer1counter, 3.14, 5.64, 2022, str);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            timer1.Enabled = true;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            timer1.Enabled = false;
        }

        private void button4_Click(object sender, EventArgs e)
        {
            CloseAndSaveExcel();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            str = Public_Path + ".xlsx";
            ExcelSet();
        }
   
        int num = 2;
        private void button3_Click(object sender, EventArgs e)
        {
            num = num + 1;
            writeExcel(num, 3.14,5.64,2022,str);
        }

        #region "保存数据到Excel"
        private void ExcelSet()
        {   
            //1.创建Applicaton对象
            xApp = new Excel.Application();
            
            //2.得到workbook对象，打开已有的文件
            xBook = xApp.Workbooks.Open(str,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value);
            //3.指定要操作的Sheet
            xSheet = xBook.Sheets[1];

            //4.向相应对位置写入相应的数据
            xSheet.Cells[1][3] = "电压";
            xSheet.Cells[2][3] = "电流";
            xSheet.Cells[3][3] = "时间";

            //制作表头
            //将第一列的A栏和C栏合并
            xRange = xSheet.Range[xSheet.Cells[1, "A"], xSheet.Cells[1, "C"]];
            xRange.Merge();
            xRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            xRange.Value = "强尼制作的文件";
            //设置表头的字体大小
            xSheet.Cells[1, 1].Font.size = 24;
            xSheet.Cells[1, 2].Font.size = 24;
            xSheet.Cells[1, 3].Font.size = 24;

            xRange = xSheet.Range[xSheet.Cells[2, "A"], xSheet.Cells[2, "C"]];
            xRange.Merge();
            xRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            xRange.Value = "大片";
            //设置表头的字体大小
            xSheet.Cells[2, 1].Font.size = 16;
            xSheet.Cells[2, 2].Font.size = 16;
            xSheet.Cells[2, 3].Font.size = 16;

            //设置对齐方式
            xRange = xSheet.get_Range("A3", "C3");
            xRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            xRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            //设置表头的字体大小
            xSheet.Cells[3, 1].Font.size = 24;
            xSheet.Cells[3, 2].Font.size = 24;
            xSheet.Cells[3, 3].Font.size = 24;
            //设置单元格大小自适应
            xApp.Columns.AutoFit();
            xApp.Rows.AutoFit();
        }

        //将数据写入已存在Excel
        public void writeExcel(int num, double voltage, double current, double Time, string filepath)
        {
            //2.得到workbook对象，打开已有的文件
            xBook = xApp.Workbooks.Open(filepath,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            Missing.Value, Missing.Value, Missing.Value, Missing.Value);
            //3.指定要操作的Sheet
            xSheet = xBook.Sheets[1];
            
            //4.向相应对位置写入相应的数据
            xSheet.Cells[1][num] = voltage;
            xSheet.Cells[2][num] = current;
            xSheet.Cells[3][num] = Time;

            //单元格设置对齐方式
            xRange = xSheet.get_Range("A" + num.ToString(), "C" + num.ToString());
            xRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            xRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            
            //设置单元格字体大小
            xSheet.Cells[num, 1].Font.size = 16;
            xSheet.Cells[num, 2].Font.size = 16;
            xSheet.Cells[num, 3].Font.size = 16;
        }

        private void CloseAndSaveExcel() 
        {
            //5.保存保存WorkBook
            xBook.Save();
            //6.从内存中关闭Excel对象
            xBook.Close();
            xSheet = null;
            xBook = null;
            //关闭EXCEL的提示框
            xApp.DisplayAlerts = false;
            //Excel从内存中退出
            xApp.Quit();
            xApp = null;
        }
        #endregion

        
    }
}
