using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Models
{
    public class RendimientoClienteMandato
    {
        public string Cliente { get; set; } = string.Empty;

        public string Mandato { get; set; } = string.Empty;

        public DateTime Fecha { get; set; }

        public decimal Rendimiento { get; set; }
    }
}
