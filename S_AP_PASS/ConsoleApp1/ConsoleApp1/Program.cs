using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.IO;
namespace ConsoleApp1
{
    class Program
    {
        static void Main(string[] args)
        {
            //string filePath = @"D:\Dixie_8L\ap_result\fail.txt"; // 替换为你想要的文件路径
            string filePath = @"D:\Harris Ap test\result\pass.txt";


            try
            {
                // 使用File.WriteAllText方法创建文件，如果文件已经存在，它会被覆盖
                File.WriteAllText(filePath, ""); // 如果你想要在文件中写入一些内容，可以提供内容作为第二个参数

                Console.WriteLine("文件已创建成功。");
            }
            catch (Exception ex)
            {
                Console.WriteLine("无法创建文件: " + ex.Message);
            }
        }
    }
}
