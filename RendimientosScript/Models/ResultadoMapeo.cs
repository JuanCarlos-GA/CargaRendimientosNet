using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Models
{
    public class ResultadoMapeo<T>
    {
        public List<T> Registros { get; set; } = new List<T>();

        public List<RegistroDescartado> Descartados { get; set; } = new List<RegistroDescartado>();
    }
}
