using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BekleyenSatışSiparişleriYönetim
{
    internal class MailJobConfig
    {
        public string JobName { get; set; }
        public string DisplayName { get; set; }
        public string ConnectionStringName { get; set; }
        public string ViewName { get; set; }
    }
}
