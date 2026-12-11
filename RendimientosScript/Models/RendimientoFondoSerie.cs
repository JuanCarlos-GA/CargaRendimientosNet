using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Models
{
    public class RendimientoFondoSerie
    {
        public string Fondo { get; set; } = string.Empty;

        public string Serie { get; set; } = string.Empty;

        public DateTime Fecha { get; set; }

        public decimal Rendimiento { get; set; }
    }
}
