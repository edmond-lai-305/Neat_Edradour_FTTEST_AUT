using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace CommonDefine
{
    [Serializable]
    [StructLayout(LayoutKind.Sequential)]
    public struct MatchInfo
    {
        public double Score;
        public double Angle;
        public double CX;
        public double CY;

        public double LTX;
        public double LTY;
        public double RTX;
        public double RTY;
        public double LBX;
        public double LBY;
        public double RBX;
        public double RBY;

        public MatchInfo(double score, double angle, double cx, double cy, double ltx, double lty, double rtx, double rty, double lbx, double lby, double rbx, double rby)
        {
            Score = score;
            Angle = angle;
            CX = cx;
            CY = cy;
            LTX = ltx;
            LTY = lty;
            RTX = rtx;
            RTY = rty;
            LBX = lbx;
            LBY = lby;
            RBX = rbx;
            RBY = rby;
        }
    }

    [Serializable]
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct RoiInfo
    {
        public double X0 { get; set; }
        public double Y0 { get; set; }
        public double X1 { get; set; }
        public double Y1 { get; set; }
        public double X2 { get; set; }
        public double Y2 { get; set; }
        public double X3 { get; set; }
        public double Y3 { get; set; }

        public double Angle { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public double CX { get; set; }
        public double CY { get; set; }
    }
}
