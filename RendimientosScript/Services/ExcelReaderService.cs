using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Services
{
    public class ExcelReaderService
    {
        public XLWorkbook AbrirExcel(string ruta)
        {
            if (string.IsNullOrWhiteSpace(ruta))
                throw new ArgumentException(
                    "La ruta del archivo es obligatoria.",
                    nameof(ruta));

            if (!File.Exists(ruta))
                throw new FileNotFoundException(
                    "No se encontró el archivo de Excel.",
                    ruta);

            try
            {
                return new XLWorkbook(ruta);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"No fue posible abrir el archivo Excel: {ruta}",
                    ex);
            }
        }
    }
}


