using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommonDefine
{
    public class KppnTypeSn
    {
        public string kppn_type = "";
        public string kppn_sn = "";

        public override string ToString()
        {
            return $"{kppn_type}={kppn_sn}";
        }
    }
}
