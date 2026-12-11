using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Models
{
    public class RegistroDescartado
    {
        public string Archivo { get; set; } = string.Empty;

        public string Hoja { get; set; } = string.Empty;

        public int Fila { get; set; }

        public int Columna { get; set; }

        public string Encabezado { get; set; } = string.Empty;

        public string Fecha { get; set; } = string.Empty;

        public string Valor { get; set; } = string.Empty;

        public string Tipo { get; set; } = string.Empty;

        public string Motivo { get; set; } = string.Empty;
    }
}
