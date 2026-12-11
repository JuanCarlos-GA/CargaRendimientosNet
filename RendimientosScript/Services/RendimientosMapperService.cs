using ClosedXML.Excel;
using RendimientosScripts.Models;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace RendimientosScripts.Services
{
    public class RendimientosMapperService
    {
        // ============================================================
        // FORMATO 1 - FONDOS
        // ============================================================

        public ResultadoMapeo<RendimientoFondo> MapearFondos(
            IXLWorksheet worksheet,
            string archivo)
        {
            var resultado = new ResultadoMapeo<RendimientoFondo>();

            try
            {
                var rango = worksheet.RangeUsed();

                if (rango == null)
                    return resultado;

                int primeraFila =
                    rango.RangeAddress.FirstAddress.RowNumber;

                int ultimaFila =
                    rango.RangeAddress.LastAddress.RowNumber;

                int primeraColumna =
                    rango.RangeAddress.FirstAddress.ColumnNumber;

                int ultimaColumna =
                    rango.RangeAddress.LastAddress.ColumnNumber;

                for (int columna = primeraColumna + 1;
                     columna <= ultimaColumna;
                     columna++)
                {
                    string fondo = worksheet
                        .Cell(primeraFila, columna)
                        .GetString()
                        .Trim();

                    if (string.IsNullOrWhiteSpace(fondo))
                        continue;

                    for (int fila = primeraFila + 1;
                         fila <= ultimaFila;
                         fila++)
                    {
                        IXLCell celdaFecha =
                            worksheet.Cell(fila, primeraColumna);

                        IXLCell celdaRendimiento =
                            worksheet.Cell(fila, columna);

                        if (!TryObtenerFecha(
                                celdaFecha,
                                out DateTime fecha))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                fondo,
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Fecha",
                                "Fecha inválida.");

                            continue;
                        }

                        if (!TryObtenerDecimal(
                                celdaRendimiento,
                                out decimal rendimiento))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                fondo,
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Rendimiento",
                                "Rendimiento inválido.");

                            continue;
                        }

                        resultado.Registros.Add(
                            new RendimientoFondo
                            {
                                Fondo = fondo,
                                Fecha = fecha,
                                Rendimiento = Math.Round(rendimiento, 15, MidpointRounding.AwayFromZero)
                            });
                    }
                }

                return resultado;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Error al mapear el formato Fondos. " +
                    $"Hoja: {worksheet.Name}",
                    ex);
            }
        }


        // ============================================================
        // FORMATO 2 - FONDO SERIES
        // ============================================================

        public ResultadoMapeo<RendimientoFondoSerie>
            MapearFondoSeries(
                IXLWorksheet worksheet,
                string archivo)
        {
            var resultado =
                new ResultadoMapeo<RendimientoFondoSerie>();

            try
            {
                var rango = worksheet.RangeUsed();

                if (rango == null)
                    return resultado;

                int primeraFila =
                    rango.RangeAddress.FirstAddress.RowNumber;

                int ultimaFila =
                    rango.RangeAddress.LastAddress.RowNumber;

                int primeraColumna =
                    rango.RangeAddress.FirstAddress.ColumnNumber;

                int ultimaColumna =
                    rango.RangeAddress.LastAddress.ColumnNumber;

                // Primera fila = encabezados.
                for (int columna = primeraColumna + 1;
                     columna <= ultimaColumna;
                     columna++)
                {
                    string encabezado = worksheet
                        .Cell(primeraFila, columna)
                        .GetString()
                        .Trim();

                    if (string.IsNullOrWhiteSpace(encabezado))
                        continue;

                    if (!TrySepararFondoSerie(
                            encabezado,
                            out string fondo,
                            out string serie))
                    {
                        resultado.Descartados.Add(
                            new RegistroDescartado
                            {
                                Archivo = archivo,
                                Hoja = worksheet.Name,
                                Fila = primeraFila,
                                Columna = columna,
                                Encabezado = encabezado,
                                Tipo = "FondoSerie",
                                Motivo =
                                    "No fue posible separar el fondo y la serie."
                            });

                        continue;
                    }

                    for (int fila = primeraFila + 1;
                         fila <= ultimaFila;
                         fila++)
                    {
                        IXLCell celdaFecha =
                            worksheet.Cell(fila, primeraColumna);

                        IXLCell celdaRendimiento =
                            worksheet.Cell(fila, columna);

                        if (!TryObtenerFecha(
                                celdaFecha,
                                out DateTime fecha))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                encabezado,
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Fecha",
                                "Fecha inválida.");

                            continue;
                        }

                        if (!TryObtenerDecimal(
                                celdaRendimiento,
                                out decimal rendimiento))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                encabezado,
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Rendimiento",
                                "Rendimiento inválido.");

                            continue;
                        }

                        resultado.Registros.Add(
                            new RendimientoFondoSerie
                            {
                                Fondo = fondo,
                                Serie = serie,
                                Fecha = fecha,
                                Rendimiento = Math.Round(rendimiento, 15, MidpointRounding.AwayFromZero)
                            });
                    }
                }

                return resultado;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Error al mapear el formato Fondo Series. " +
                    $"Hoja: {worksheet.Name}",
                    ex);
            }
        }


        // ============================================================
        // FORMATO 3 - CLIENTES / MANDATOS
        // ============================================================

        public ResultadoMapeo<RendimientoClienteMandato>
            MapearClientesMandatos(
                IXLWorksheet worksheet,
                string archivo)
        {
            var resultado =
                new ResultadoMapeo<RendimientoClienteMandato>();

            try
            {
                var rango = worksheet.RangeUsed();

                if (rango == null)
                    return resultado;

                int primeraFila =
                    rango.RangeAddress.FirstAddress.RowNumber;

                int ultimaFila =
                    rango.RangeAddress.LastAddress.RowNumber;

                int primeraColumna =
                    rango.RangeAddress.FirstAddress.ColumnNumber;

                int ultimaColumna =
                    rango.RangeAddress.LastAddress.ColumnNumber;

                int filaClientes = primeraFila;
                int filaMandatos = primeraFila + 1;
                int primeraFilaDatos = primeraFila + 2;

                for (int columna = primeraColumna + 1;
                     columna <= ultimaColumna;
                     columna++)
                {
                    string cliente = worksheet
                        .Cell(filaClientes, columna)
                        .GetString()
                        .Trim();

                    string mandato = worksheet
                        .Cell(filaMandatos, columna)
                        .GetString()
                        .Trim();

                    if (string.IsNullOrWhiteSpace(cliente) ||
                        string.IsNullOrWhiteSpace(mandato))
                    {
                        resultado.Descartados.Add(
                            new RegistroDescartado
                            {
                                Archivo = archivo,
                                Hoja = worksheet.Name,
                                Fila = filaClientes,
                                Columna = columna,
                                Encabezado = cliente,
                                Valor = mandato,
                                Tipo = "ClienteMandato",
                                Motivo =
                                    "Cliente o mandato vacío."
                            });

                        continue;
                    }

                    for (int fila = primeraFilaDatos;
                         fila <= ultimaFila;
                         fila++)
                    {
                        IXLCell celdaFecha =
                            worksheet.Cell(fila, primeraColumna);

                        IXLCell celdaRendimiento =
                            worksheet.Cell(fila, columna);

                        if (!TryObtenerFecha(
                                celdaFecha,
                                out DateTime fecha))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                $"{cliente} | {mandato}",
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Fecha",
                                "Fecha inválida.");

                            continue;
                        }

                        if (!TryObtenerDecimal(
                                celdaRendimiento,
                                out decimal rendimiento))
                        {
                            AgregarDescartado(
                                resultado.Descartados,
                                archivo,
                                worksheet,
                                fila,
                                columna,
                                $"{cliente} | {mandato}",
                                celdaFecha.GetString(),
                                celdaRendimiento.GetString(),
                                "Rendimiento",
                                "Rendimiento inválido.");

                            continue;
                        }

                        resultado.Registros.Add(
                            new RendimientoClienteMandato
                            {
                                Cliente = cliente,
                                Mandato = mandato,
                                Fecha = fecha,
                                Rendimiento = Math.Round(rendimiento, 15, MidpointRounding.AwayFromZero)
                            });
                    }
                }

                return resultado;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Error al mapear el formato Clientes/Mandatos. " +
                    $"Hoja: {worksheet.Name}",
                    ex);
            }
        }


        // ============================================================
        // SEPARAR FONDO / SERIE
        // ============================================================

        private bool TrySepararFondoSerie(
            string encabezado,
            out string fondo,
            out string serie)
        {
            fondo = string.Empty;
            serie = string.Empty;

            if (string.IsNullOrWhiteSpace(encabezado))
                return false;

            try
            {
                string[] partes = encabezado
                    .Split(
                        ' ',
                        (char)StringSplitOptions.RemoveEmptyEntries);

                if (partes.Length < 2)
                    return false;

                // Todo menos la última parte = Fondo.
                fondo = string.Join(
                    " ",
                   partes.Take(partes.Length - 1).ToArray());

                // Última parte = Serie.
                serie = partes[partes.Length - 1];

                return !string.IsNullOrWhiteSpace(fondo) &&
                       !string.IsNullOrWhiteSpace(serie);
            }
            catch
            {
                return false;
            }
        }


        // ============================================================
        // FECHA
        // ============================================================

        private bool TryObtenerFecha(
            IXLCell cell,
            out DateTime fecha)
        {
            fecha = default;

            if (cell.IsEmpty())
                return false;

            try
            {
                if (cell.TryGetValue<DateTime>(out fecha))
                    return true;

                string valor = cell.GetString().Trim();

                if (string.IsNullOrWhiteSpace(valor))
                    return false;

                string[] formatos =
                {
                    "dd/MM/yyyy",
                    "d/M/yyyy",
                    "dd-MM-yyyy",
                    "d-M-yyyy",
                    "dd-MMM-yy",
                    "d-MMM-yy",
                    "dd-MMM-yyyy",
                    "d-MMM-yyyy"
                };

                return DateTime.TryParseExact(
                    valor,
                    formatos,
                    CultureInfo.GetCultureInfo("es-MX"),
                    DateTimeStyles.None,
                    out fecha);
            }
            catch
            {
                return false;
            }
        }


        // ============================================================
        // DECIMAL
        // ============================================================

        private bool TryObtenerDecimal(
            IXLCell cell,
            out decimal valor)
        {
            valor = default;

            if (cell.IsEmpty())
                return false;

            try
            {
                if (cell.TryGetValue<decimal>(out decimal numero))
                {
                    valor = numero;
                    return true;
                }

                string texto = cell.GetString().Trim();

                if (string.IsNullOrWhiteSpace(texto))
                    return false;

                bool tienePorcentaje =
                    texto.EndsWith("%");

                if (tienePorcentaje)
                    texto = texto.Substring(0, texto.Length - 1).Trim();

                if (!decimal.TryParse(
                        texto,
                        NumberStyles.AllowLeadingSign |
                        NumberStyles.AllowDecimalPoint |
                        NumberStyles.AllowThousands,
                        CultureInfo.InvariantCulture,
                        out decimal resultado))
                {
                    return false;
                }

                if (tienePorcentaje)
                    resultado /= 100m;

                valor = resultado;

                return true;
            }
            catch
            {
                return false;
            }
        }


        // ============================================================
        // DESCARTADOS
        // ============================================================

        private void AgregarDescartado(
            List<RegistroDescartado> descartados,
            string archivo,
            IXLWorksheet worksheet,
            int fila,
            int columna,
            string encabezado,
            string fecha,
            string valor,
            string tipo,
            string motivo)
        {
            descartados.Add(
                new RegistroDescartado
                {
                    Archivo = archivo,
                    Hoja = worksheet.Name,
                    Fila = fila,
                    Columna = columna,
                    Encabezado = encabezado,
                    Fecha = fecha,
                    Valor = valor,
                    Tipo = tipo,
                    Motivo = motivo
                });
        }
    }
}