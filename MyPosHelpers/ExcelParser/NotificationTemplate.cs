using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelParser
{
    internal class NotificationTemplate
    {
        public string Event { get; set; } = default!;
        public string TemplateKey { get; set; } = default!;
        public Dictionary<string, string> Translations { get; set; } = new();
    }
}
