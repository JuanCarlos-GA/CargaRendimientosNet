using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Services
{

    public class ExcelValidationService
    {
        public bool ValidarFormatoFondos(
            IXLWorksheet hoja,
            out List<string> errores)
        {
            errores = new List<string>();

            try
            {
                ValidarHojaConDatos(hoja, errores);

                if (errores.Count > 0)
                    return false;

                var primeraFila = hoja.FirstRowUsed().RowNumber();
                var ultimaFila = hoja.LastRowUsed().RowNumber();
                var ultimaColumna = hoja.LastColumnUsed().ColumnNumber();

                ValidarEncabezadoFecha(
                    hoja.Cell(primeraFila, 1),
                    errores);

                if (ultimaColumna < 2)
                    errores.Add(
                        "El archivo debe contener al menos una columna de fondos.");

                // Verificar que las columnas de fondos tengan encabezado.
                for (int columna = 2; columna <= ultimaColumna; columna++)
                {
                    if (string.IsNullOrWhiteSpace(
                        hoja.Cell(primeraFila, columna).GetString()))
                    {
                        errores.Add(
                            $"Falta el encabezado del fondo en la columna {columna}.");
                    }
                }

                // Revisar que haya al menos una fecha válida en los datos.
                bool existeFechaValida = false;

                for (int fila = primeraFila + 1;
                     fila <= ultimaFila;
                     fila++)
                {
                    if (TryObtenerFecha(hoja.Cell(fila, 1), out _))
                    {
                        existeFechaValida = true;
                        break;
                    }
                }

                if (!existeFechaValida)
                    errores.Add(
                        "No se encontraron fechas válidas en las filas de datos.");
            }
            catch (Exception ex)
            {
                errores.Add(
                    $"Error al validar el formato de Fondos: {ex.Message}");
            }

            return errores.Count == 0;
        }

        public bool ValidarFormatoFondoSeries(
            IXLWorksheet hoja,
            out List<string> errores)
        {
            errores = new List<string>();

            try
            {
                ValidarHojaConDatos(hoja, errores);

                if (errores.Count > 0)
                    return false;

                var primeraFila = hoja.FirstRowUsed().RowNumber();
                var ultimaFila = hoja.LastRowUsed().RowNumber();
                var ultimaColumna = hoja.LastColumnUsed().ColumnNumber();

                ValidarEncabezadoFecha(
                    hoja.Cell(primeraFila, 1),
                    errores);

                if (ultimaColumna < 2)
                    errores.Add(
                        "El archivo debe contener al menos una columna de Fondo-Serie.");

                for (int columna = 2; columna <= ultimaColumna; columna++)
                {
                    string encabezado = hoja
                        .Cell(primeraFila, columna)
                        .GetString()
                        .Trim();

                    if (string.IsNullOrWhiteSpace(encabezado))
                    {
                        errores.Add(
                            $"Falta el encabezado de Fondo-Serie en la columna {columna}.");
                        continue;
                    }

                    // Ejemplos válidos: STEREAL A, STEREAL B1.
                    var partes = encabezado.Split(
                        ' ',
                        (char)StringSplitOptions.RemoveEmptyEntries);

                    if (partes.Length < 2)
                    {
                        errores.Add(
                            $"El encabezado '{encabezado}' no permite identificar " +
                            "el fondo y la serie.");
                    }
                }

                bool existeFechaValida = false;

                for (int fila = primeraFila + 1;
                     fila <= ultimaFila;
                     fila++)
                {
                    if (TryObtenerFecha(hoja.Cell(fila, 1), out _))
                    {
                        existeFechaValida = true;
                        break;
                    }
                }

                if (!existeFechaValida)
                    errores.Add(
                        "No se encontraron fechas válidas en las filas de datos.");
            }
            catch (Exception ex)
            {
                errores.Add(
                    $"Error al validar el formato de Fondo-Series: {ex.Message}");
            }

            return errores.Count == 0;
        }

        public bool ValidarFormatoMandatos(
            IXLWorksheet hoja,
            out List<string> errores)
        {
            errores = new List<string>();

            try
            {
                ValidarHojaConDatos(hoja, errores);

                if (errores.Count > 0)
                    return false;

                var primeraFila = hoja.FirstRowUsed().RowNumber();
                var ultimaFila = hoja.LastRowUsed().RowNumber();
                var ultimaColumna = hoja.LastColumnUsed().ColumnNumber();

                // Mandatos utiliza dos filas de encabezados:
                // fila 1: Cliente
                // fila 2: Mandato
                if (ultimaFila < primeraFila + 2)
                {
                    errores.Add(
                        "El archivo debe contener dos filas de encabezados " +
                        "y al menos una fila de datos.");
                    return false;
                }

                if (ultimaColumna < 2)
                {
                    errores.Add(
                        "El archivo debe contener al menos una columna de mandatos.");
                }

                for (int columna = 2; columna <= ultimaColumna; columna++)
                {
                    string cliente = hoja
                        .Cell(primeraFila, columna)
                        .GetString()
                        .Trim();

                    string mandato = hoja
                        .Cell(primeraFila + 1, columna)
                        .GetString()
                        .Trim();

                    if (string.IsNullOrWhiteSpace(cliente))
                    {
                        errores.Add(
                            $"Falta el encabezado del cliente en la columna {columna}.");
                    }

                    if (string.IsNullOrWhiteSpace(mandato))
                    {
                        errores.Add(
                            $"Falta el encabezado del mandato en la columna {columna}.");
                    }
                }

                bool existeFechaValida = false;

                for (int fila = primeraFila + 2;
                     fila <= ultimaFila;
                     fila++)
                {
                    if (TryObtenerFecha(hoja.Cell(fila, 1), out _))
                    {
                        existeFechaValida = true;
                        break;
                    }
                }

                if (!existeFechaValida)
                    errores.Add(
                        "No se encontraron fechas válidas después de los encabezados.");
            }
            catch (Exception ex)
            {
                errores.Add(
                    $"Error al validar el formato de Mandatos: {ex.Message}");
            }

            return errores.Count == 0;
        }

        private static void ValidarHojaConDatos(
            IXLWorksheet hoja,
            List<string> errores)
        {
            if (hoja.FirstRowUsed() == null ||
                hoja.LastRowUsed() == null ||
                hoja.LastColumnUsed() == null)
            {
                errores.Add("La hoja está vacía.");
            }
        }

        private static void ValidarEncabezadoFecha(
            IXLCell celda,
            List<string> errores)
        {
            string encabezado = celda.GetString().Trim();

            if (!encabezado.Equals(
                "Fecha",
                StringComparison.OrdinalIgnoreCase))
            {
                errores.Add(
                    "La primera columna debe tener el encabezado 'Fecha'.");
            }
        }

        private static bool TryObtenerFecha(
            IXLCell celda,
            out DateTime fecha)
        {
            fecha = default;

            if (celda.TryGetValue<DateTime>(out fecha))
                return true;

            string valor = celda.GetString().Trim();

            return DateTime.TryParse(
                valor,
                CultureInfo.GetCultureInfo("es-MX"),
                DateTimeStyles.None,
                out fecha);
        }
    }

}
