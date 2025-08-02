using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Runtime.InteropServices;

namespace 读写Excel
{
    static class Program
    {
        /// <summary>
        /// 应用程序的主入口点。
        /// </summary>
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }

        [StructLayoutAttribute(LayoutKind.Sequential)]
        public struct DataGridViewContent
        {
            public string DataGridViewNum;
            public string DataGridViewVoltage;
            public string DataGridViewCurrent;
            public string DataGridViewTime;
        }
    }
}
