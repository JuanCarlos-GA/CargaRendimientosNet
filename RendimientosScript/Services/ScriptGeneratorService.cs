using RendimientosScripts.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RendimientosScripts.Services
{
    public class ScriptGeneratorService
    {
        private const int RegistrosPorBloque = 500;

        public string GenerarScriptFondosHistoricos(
            IEnumerable<RendimientoFondo> registros, string tablaDestino)
        {
            try
            {
                var lista = registros.ToList();

                if (lista.Count == 0)
                {
                    return "-- No existen registros válidos para procesar.";
                }

                var sb = new StringBuilder();

                AgregarEncabezado(sb, tablaDestino == "tbl_rendimiento_benchmark" ? "Rendimientos Fondos-Benchmark" : "Rendimientos fondos");

                AgregarLimpiezaTemporales(sb);

                AgregarCargaDatosExcel(sb, lista);

                AgregarResolucionFondos(sb);

                AgregarMergeFondosHistoricos(sb, tablaDestino);

                AgregarReporteNoEncontrados(sb);

                AgregarCommit(sb);

                return sb.ToString();
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    "No fue posible generar el script de Fondos Históricos.",
                    ex);
            }
        }


        // ============================================================
        // ENCABEZADO
        // ============================================================

        private void AgregarEncabezado(
        StringBuilder sb,
        string descripcion)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- MIGRACIÓN DE RENDIMIENTOS");
            sb.AppendLine($"-- Tipo: {descripcion}");
            sb.AppendLine("-- Generado automáticamente por RendimientosMigracion");
            sb.AppendLine($"-- Fecha generación: {DateTime.Now:dd/MM/yyyy HH:mm:ss}");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();
        }


        // ============================================================
        // LIMPIEZA
        // ============================================================

        private void AgregarLimpiezaTemporales(StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 1. LIMPIEZA DE TABLAS TEMPORALES");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();
            sb.AppendLine("set define off;");
            sb.AppendLine();
            sb.AppendLine("DELETE FROM TMP_REND_FONDOS;");
            sb.AppendLine();

            sb.AppendLine("DELETE FROM TMP_FONDOS_RESUELTOS;");
            sb.AppendLine();

            sb.AppendLine("COMMIT;");
            sb.AppendLine();
        }


        // ============================================================
        // CARGA DE DATOS DEL EXCEL
        // ============================================================

        private void AgregarCargaDatosExcel(
            StringBuilder sb,
            List<RendimientoFondo> registros)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 2. CARGA DE DATOS PROVENIENTES DEL EXCEL");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            for (int inicio = 0;
                 inicio < registros.Count;
                 inicio += RegistrosPorBloque)
            {
                var bloque = registros
                    .Skip(inicio)
                    .Take(RegistrosPorBloque)
                    .ToList();

                sb.AppendLine("INSERT ALL");

                foreach (var registro in bloque)
                {
                    sb.AppendLine("    INTO TMP_REND_FONDOS");
                    sb.AppendLine("    (");
                    sb.AppendLine("        FC_CLAVEPIZARRA,");
                    sb.AppendLine("        FD_FECHA,");
                    sb.AppendLine("        FN_RENDIMIENTO");
                    sb.AppendLine("    )");
                    sb.AppendLine("    VALUES");
                    sb.AppendLine("    (");
                    sb.AppendLine(
                        $"        {SqlString(registro.Fondo)},");
                    sb.AppendLine(
                        $"        TO_DATE('{registro.Fecha:dd/MM/yyyy}', 'DD/MM/YYYY'),");
                    sb.AppendLine(
                        $"        {SqlDecimal(registro.Rendimiento)}");
                    sb.AppendLine("    )");
                }

                sb.AppendLine("SELECT 1 FROM DUAL;");
                sb.AppendLine();

                sb.AppendLine(
                    $"-- Bloque: {inicio + 1} - " +
                    $"{Math.Min(inicio + RegistrosPorBloque, registros.Count)}");

                sb.AppendLine();
            }

            sb.AppendLine("COMMIT;");
            sb.AppendLine();
        }


        // ============================================================
        // RESOLUCIÓN DE FONDOS
        // ============================================================

        private void AgregarResolucionFondos(
            StringBuilder sb, string tipo = "fondo")
        {
            string tablaTemporal = tipo == "fondo" ? "TMP_REND_FONDOS" : "TMP_REND_FONDO_SERIE";
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 3. RESOLUCIÓN DE FI_FONDOID");
            sb.AppendLine("--");
            sb.AppendLine("-- Primero se busca en TBL_CAT_FONDOGENERALES.");
            sb.AppendLine("-- Si no existe, se busca en TBL_BITACORA_FDCVEPIZARRA.");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine("INSERT INTO TMP_FONDOS_RESUELTOS");
            sb.AppendLine("(");
            sb.AppendLine("    FC_CLAVEPIZARRA,");
            sb.AppendLine("    FI_FONDOID");
            sb.AppendLine(")");
            sb.AppendLine("SELECT");
            sb.AppendLine("    X.FC_CLAVEPIZARRA,");
            sb.AppendLine("    COALESCE(");
            sb.AppendLine("        F.FI_FONDOID,");
            sb.AppendLine("        B.FI_FONDOID");
            sb.AppendLine("    ) AS FI_FONDOID");
            sb.AppendLine("FROM");
            sb.AppendLine("(");
            sb.AppendLine("    SELECT DISTINCT");
            sb.AppendLine("        FC_CLAVEPIZARRA");
            sb.AppendLine($"    FROM {tablaTemporal}");
            sb.AppendLine(") X");
            sb.AppendLine("LEFT JOIN TBL_CAT_FONDOGENERALES F");
            sb.AppendLine("    ON F.FC_CLAVEPIZARRA = X.FC_CLAVEPIZARRA");
            sb.AppendLine("LEFT JOIN");
            sb.AppendLine("(");
            sb.AppendLine("    SELECT");
            sb.AppendLine("        FC_CVEPIZARRA,");
            sb.AppendLine("        MIN(FI_FONDOID) AS FI_FONDOID");
            sb.AppendLine("    FROM TBL_BITACORA_FDCVEPIZARRA");
            sb.AppendLine("    GROUP BY FC_CVEPIZARRA");
            sb.AppendLine(") B");
            sb.AppendLine("    ON B.FC_CVEPIZARRA = X.FC_CLAVEPIZARRA");
            sb.AppendLine("   AND F.FI_FONDOID IS NULL;");
            sb.AppendLine();

            sb.AppendLine("COMMIT;");
            sb.AppendLine();
        }


        // ============================================================
        // MERGE
        // ============================================================

        private void AgregarMergeFondosHistoricos(
    StringBuilder sb,
    string tablaDestino)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 4. ACTUALIZACIÓN / INSERCIÓN");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine($"MERGE INTO {tablaDestino} T");
            sb.AppendLine("USING");
            sb.AppendLine("(");
            sb.AppendLine("    SELECT");
            sb.AppendLine("        R.FD_FECHA,");
            sb.AppendLine("        F.FI_FONDOID,");
            sb.AppendLine("        R.FN_RENDIMIENTO");
            sb.AppendLine("    FROM TMP_REND_FONDOS R");
            sb.AppendLine("    INNER JOIN TMP_FONDOS_RESUELTOS F");
            sb.AppendLine("        ON F.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA");
            sb.AppendLine("    WHERE F.FI_FONDOID IS NOT NULL");
            sb.AppendLine(") S");
            sb.AppendLine("ON");
            sb.AppendLine("(");
            sb.AppendLine("       T.FI_FONDOID = S.FI_FONDOID");
            sb.AppendLine("   AND T.FD_FECHA   = S.FD_FECHA");
            sb.AppendLine(")");
            sb.AppendLine();
            sb.AppendLine("WHEN MATCHED THEN");
            sb.AppendLine("    UPDATE SET");
            sb.AppendLine("        FN_RENDDIRECTO = S.FN_RENDIMIENTO,");
            sb.AppendLine("        FD_FECHAMOD = SYSDATE,");
            sb.AppendLine("        FI_USERMOD = 1");
            sb.AppendLine();
            sb.AppendLine("WHEN NOT MATCHED THEN");
            sb.AppendLine("    INSERT");
            sb.AppendLine("    (");
            sb.AppendLine("        FI_IARCHIVOID,");
            sb.AppendLine("        FD_FECHA,");
            sb.AppendLine("        FI_FONDOID,");
            sb.AppendLine("        FN_RENDDIRECTO,");
            sb.AppendLine("        FI_USERALTA");
            sb.AppendLine("    )");
            sb.AppendLine("    VALUES");
            sb.AppendLine("    (");
            sb.AppendLine("        NULL,");
            sb.AppendLine("        S.FD_FECHA,");
            sb.AppendLine("        S.FI_FONDOID,");
            sb.AppendLine("        S.FN_RENDIMIENTO,");
            sb.AppendLine("        1");
            sb.AppendLine("    );");
            sb.AppendLine();

            sb.AppendLine("COMMIT;");
            sb.AppendLine();
        }


        // ============================================================
        // REPORTE DE NO ENCONTRADOS
        // ============================================================

        private void AgregarReporteNoEncontrados(
            StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 5. REGISTROS CUYO FONDO NO PUDO SER RESUELTO");
            sb.AppendLine("--");
            sb.AppendLine("-- Estos registros NO fueron insertados/actualizados.");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine("SELECT");
            sb.AppendLine("    R.FC_CLAVEPIZARRA,");
            sb.AppendLine("    R.FD_FECHA,");
            sb.AppendLine("    R.FN_RENDIMIENTO");
            sb.AppendLine("FROM TMP_REND_FONDOS R");
            sb.AppendLine("LEFT JOIN TMP_FONDOS_RESUELTOS F");
            sb.AppendLine("    ON F.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA");
            sb.AppendLine("WHERE F.FI_FONDOID IS NULL");
            sb.AppendLine("ORDER BY");
            sb.AppendLine("    R.FC_CLAVEPIZARRA,");
            sb.AppendLine("    R.FD_FECHA;");
            sb.AppendLine();
        }


        // ============================================================
        // COMMIT FINAL
        // ============================================================

        private void AgregarCommit(StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 6. FINALIZACIÓN");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();
            sb.AppendLine("COMMIT;");
            sb.AppendLine();
            sb.AppendLine("-- FIN DEL SCRIPT");
        }


        // ============================================================
        // UTILIDADES SQL
        // ============================================================

        private string SqlString(string valor)
        {
            if (string.IsNullOrEmpty(valor))
                return "NULL";

            // Escapa ' → ''
            return $"'{valor.Replace("'", "''")}'";
        }


        private string SqlDecimal(decimal valor)
        {
            return valor
                .ToString(
                    System.Globalization.CultureInfo.InvariantCulture);
        }


        public string GenerarScriptFondoSeries(
     IEnumerable<RendimientoFondoSerie> registros)
        {
            var sb = new StringBuilder();

            try
            {
                var lista = registros.ToList();

                AgregarEncabezado(
                    sb,
                    "RENDIMIENTOS FONDO-SERIE");

                AgregarLimpiezaFondoSeries(sb);

                AgregarCargaFondoSeries(
                    sb,
                    lista);

                AgregarResolucionFondos(
                    sb, "serie");

                AgregarResolucionFondoSeries(
                    sb);

                AgregarMergeFondoSeries(
                    sb);

                AgregarReporteFondoSeriesNoEncontrados(
                    sb);

                sb.AppendLine("-- ============================================================");
                sb.AppendLine("-- FINALIZACIÓN");
                sb.AppendLine("-- ============================================================");
                sb.AppendLine();
                sb.AppendLine("COMMIT;");
                sb.AppendLine();

                return sb.ToString();
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    "Ocurrió un error al generar el script de Fondo-Series.",
                    ex);
            }
        }

        private void AgregarCargaFondoSeries(
        StringBuilder sb,
        List<RendimientoFondoSerie> registros)
            {
                sb.AppendLine("-- ============================================================");
                sb.AppendLine("-- 2. CARGA DE DATOS DEL EXCEL");
                sb.AppendLine("-- ============================================================");
                sb.AppendLine();

                for (int inicio = 0;
                     inicio < registros.Count;
                     inicio += RegistrosPorBloque)
                {
                    var bloque = registros
                        .Skip(inicio)
                        .Take(RegistrosPorBloque)
                        .ToList();

                    sb.AppendLine("INSERT ALL");

                    foreach (var registro in bloque)
                    {
                        sb.AppendLine("    INTO TMP_REND_FONDO_SERIE");
                        sb.AppendLine("    (");
                        sb.AppendLine("        FC_CLAVEPIZARRA,");
                        sb.AppendLine("        FC_CLASESERIE,");
                        sb.AppendLine("        FD_FECHA,");
                        sb.AppendLine("        FN_RENDIMIENTO");
                        sb.AppendLine("    )");
                        sb.AppendLine("    VALUES");
                        sb.AppendLine("    (");
                        sb.AppendLine(
                            $"        {SqlString(registro.Fondo)},");
                        sb.AppendLine(
                            $"        {SqlString(registro.Serie)},");
                        sb.AppendLine(
                            $"        TO_DATE('{registro.Fecha:dd/MM/yyyy}', 'DD/MM/YYYY'),");
                        sb.AppendLine(
                            $"        {SqlDecimal(registro.Rendimiento)}");
                        sb.AppendLine("    )");
                    }

                    sb.AppendLine("SELECT 1 FROM DUAL;");
                    sb.AppendLine();
                }
            }

        private void AgregarResolucionFondoSeries(
             StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 4. RESOLUCIÓN DE FONDO + SERIE");
            sb.AppendLine("--");
            sb.AppendLine("-- La serie se resuelve mediante:");
            sb.AppendLine("-- FI_FONDOID + FC_CLASESERIE");
            sb.AppendLine("--");
            sb.AppendLine("-- NO se utiliza FC_FONDOSERIE.");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine("INSERT INTO TMP_FONDOS_SERIES_RESUELTOS");
            sb.AppendLine("(");
            sb.AppendLine("    FC_CLAVEPIZARRA,");
            sb.AppendLine("    FC_CLASESERIE,");
            sb.AppendLine("    FI_FONDOSERIEGRALID");
            sb.AppendLine(")");
            sb.AppendLine("SELECT DISTINCT");
            sb.AppendLine("    R.FC_CLAVEPIZARRA,");
            sb.AppendLine("    R.FC_CLASESERIE,");
            sb.AppendLine("    FS.FI_FONDOSERIEGRALID");
            sb.AppendLine("FROM TMP_REND_FONDO_SERIE R");
            sb.AppendLine("INNER JOIN TMP_FONDOS_RESUELTOS F");
            sb.AppendLine("    ON F.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA");
            sb.AppendLine("INNER JOIN TBL_CAT_FDSRGENERALES FS");
            sb.AppendLine("    ON FS.FI_FONDOID = F.FI_FONDOID");
            sb.AppendLine("   AND FS.FC_CLASESERIE = R.FC_CLASESERIE");
            sb.AppendLine("WHERE F.FI_FONDOID IS NOT NULL;");
            sb.AppendLine();
        }

        private void AgregarMergeFondoSeries(
            StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- MERGE DE RENDIMIENTOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine(@"
            MERGE INTO TBL_OPE_RENDIMIENTOFONDOSERIE_IRV T
            USING
            (
                SELECT
                    R.FD_FECHA,
                    FS.FI_FONDOSERIEGRALID,
                    R.FN_RENDIMIENTO
                FROM TMP_REND_FONDO_SERIE R
                INNER JOIN TMP_FONDOS_SERIES_RESUELTOS FS
                    ON FS.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA
                   AND FS.FC_CLASESERIE = R.FC_CLASESERIE
            ) S
            ON
            (
                   T.FI_IDFONDOSERIE = S.FI_FONDOSERIEGRALID
               AND T.FD_FECHARENDIMIENTO = S.FD_FECHA
            )
            WHEN MATCHED THEN
                UPDATE SET
                    FN_RENDIMIENTO = S.FN_RENDIMIENTO
            WHEN NOT MATCHED THEN
                INSERT
                (
                    FI_IDFONDOSERIE,
                    FD_FECHARENDIMIENTO,
                    FN_RENDIMIENTO,
                    FD_FECHAALTA
                )
                VALUES
                (
                    S.FI_FONDOSERIEGRALID,
                    S.FD_FECHA,
                    S.FN_RENDIMIENTO,
                    SYSDATE
                );
            ");

            sb.AppendLine();
        }

        private void AgregarLimpiezaFondoSeries(StringBuilder sb)
        {
            sb.AppendLine("-- Limpieza de tablas temporales");
            sb.AppendLine("set define off;");
            sb.AppendLine();
            sb.AppendLine("DELETE FROM TMP_REND_FONDO_SERIE;");
            sb.AppendLine("DELETE FROM TMP_FONDOS_SERIES_RESUELTOS;");
            sb.AppendLine("DELETE FROM TMP_FONDOS_RESUELTOS;");

            sb.AppendLine();
        }

        private void AgregarReporteFondoSeriesNoEncontrados(
    StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- REGISTROS NO PROCESADOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            // ============================================================
            // CASO 1: FONDO NO ENCONTRADO
            // ============================================================

            sb.AppendLine("-- ------------------------------------------------------------");
            sb.AppendLine("-- 1. Pizarra/Fondo no encontrado");
            sb.AppendLine("-- ------------------------------------------------------------");

            sb.AppendLine(@"
        SELECT
            R.FC_CLAVEPIZARRA,
            R.FC_CLASESERIE,
            R.FD_FECHA,
            R.FN_RENDIMIENTO
        FROM TMP_REND_FONDO_SERIE R
        LEFT JOIN TMP_FONDOS_RESUELTOS F
            ON F.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA
        WHERE F.FI_FONDOID IS NULL
        ORDER BY
            R.FC_CLAVEPIZARRA,
            R.FC_CLASESERIE,
            R.FD_FECHA;
        ");

            sb.AppendLine();

            // ============================================================
            // CASO 2: FONDO ENCONTRADO, SERIE NO ENCONTRADA
            // ============================================================

            sb.AppendLine("-- ------------------------------------------------------------");
            sb.AppendLine("-- 2. Fondo encontrado, pero Serie no encontrada");
            sb.AppendLine("-- ------------------------------------------------------------");

            sb.AppendLine(@"
        SELECT
            R.FC_CLAVEPIZARRA,
            F.FI_FONDOID,
            R.FC_CLASESERIE,
            R.FD_FECHA,
            R.FN_RENDIMIENTO
        FROM TMP_REND_FONDO_SERIE R
        INNER JOIN TMP_FONDOS_RESUELTOS F
            ON F.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA
        LEFT JOIN TMP_FONDOS_SERIES_RESUELTOS FS
            ON FS.FC_CLAVEPIZARRA = R.FC_CLAVEPIZARRA
           AND FS.FC_CLASESERIE = R.FC_CLASESERIE
        WHERE F.FI_FONDOID IS NOT NULL
          AND FS.FI_FONDOSERIEGRALID IS NULL
        ORDER BY
            R.FC_CLAVEPIZARRA,
            R.FC_CLASESERIE,
            R.FD_FECHA;
        ");

            sb.AppendLine();
        }


        public string GenerarScriptMandatos(
    IEnumerable<RendimientoClienteMandato> registros)
        {
            try
            {
                var lista = registros.ToList();
                var sb = new StringBuilder();

                AgregarEncabezado(
                    sb,
                    "RENDIMIENTOS DE MANDATOS");

                AgregarLimpiezaMandatos(sb);

                AgregarCargaMandatos(
                    sb,
                    lista);

                AgregarResolucionClientes(sb);

                AgregarResolucionMandatos(sb);

                AgregarMergeMandatos(sb);

                AgregarReporteMandatosNoEncontrados(sb);

                sb.AppendLine();
                sb.AppendLine("-- ============================================================");
                sb.AppendLine("-- FINALIZACIÓN");
                sb.AppendLine("-- ============================================================");
                sb.AppendLine();

                sb.AppendLine("COMMIT;");
                sb.AppendLine();

                return sb.ToString();
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    "Ocurrió un error al generar el script de Mandatos.",
                    ex);
            }
        }

        private void AgregarLimpiezaMandatos(
            StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- LIMPIEZA DE TABLAS TEMPORALES");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();
            sb.AppendLine("set define off;");
            sb.AppendLine();
            sb.AppendLine(
                "DELETE FROM TMP_REND_CLIENTE_MANDATO;");

            sb.AppendLine(
                "DELETE FROM TMP_MANDATOS_RESUELTOS;");

            sb.AppendLine(
                "DELETE FROM TMP_CLIENTES_RESUELTOS;");

            sb.AppendLine();
        }

        private void AgregarCargaMandatos(
    StringBuilder sb,
    List<RendimientoClienteMandato> registros)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- 2. CARGA DE RENDIMIENTOS DE MANDATOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            for (int inicio = 0;
                 inicio < registros.Count;
                 inicio += RegistrosPorBloque)
            {
                var bloque = registros
                    .Skip(inicio)
                    .Take(RegistrosPorBloque)
                    .ToList();

                sb.AppendLine("INSERT ALL");

                foreach (var registro in bloque)
                {
                    sb.AppendLine(
                        "    INTO TMP_REND_CLIENTE_MANDATO");

                    sb.AppendLine(
                        "    (");

                    sb.AppendLine(
                        "        FC_CLIENTE,");

                    sb.AppendLine(
                        "        FC_MANDATO,");

                    sb.AppendLine(
                        "        FD_FECHA,");

                    sb.AppendLine(
                        "        FN_RENDIMIENTO");

                    sb.AppendLine(
                        "    )");

                    sb.AppendLine(
                        "    VALUES");

                    sb.AppendLine(
                        "    (");

                    sb.AppendLine(
                        $"        {SqlString(registro.Cliente)},");

                    sb.AppendLine(
                        $"        {SqlString(registro.Mandato)},");

                    sb.AppendLine(
                        $"        TO_DATE('{registro.Fecha:dd/MM/yyyy}', 'DD/MM/YYYY'),");

                    sb.AppendLine(
                        $"        {SqlDecimal(registro.Rendimiento)}");

                    sb.AppendLine(
                        "    )");
                }

                sb.AppendLine("SELECT 1 FROM DUAL;");
                sb.AppendLine();
            }
        }

        private void AgregarResolucionClientes(
    StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- RESOLUCIÓN DE CLIENTES");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine(@"
        INSERT INTO TMP_CLIENTES_RESUELTOS
        (
            FC_CLIENTE,
            FI_CLIENTEID
        )
        SELECT DISTINCT
            R.FC_CLIENTE,
            C.FI_CLIENTEID
        FROM TMP_REND_CLIENTE_MANDATO R
        INNER JOIN TBL_CAT_CLIENTES C
            ON C.FC_NOMBRERAZONSOCIAL = R.FC_CLIENTE;
        ");

            sb.AppendLine();
        }

        private void AgregarResolucionMandatos(
    StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- RESOLUCIÓN DE MANDATOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine(@"
        INSERT INTO TMP_MANDATOS_RESUELTOS
        (
            FC_CLIENTE,
            FC_MANDATO,
            FI_CLIENTEID,
            FI_MANDATOID
        )
        SELECT DISTINCT
            R.FC_CLIENTE,
            R.FC_MANDATO,
            C.FI_CLIENTEID,
            M.FI_MANDATOID
        FROM TMP_REND_CLIENTE_MANDATO R
        INNER JOIN TMP_CLIENTES_RESUELTOS C
            ON C.FC_CLIENTE = R.FC_CLIENTE
        INNER JOIN TBL_CAT_MANDATOS M
            ON M.FI_CLIENTEID = C.FI_CLIENTEID
           AND M.FC_DESCRIPCIONMANDATO = R.FC_MANDATO;
        ");

            sb.AppendLine();
        }

        private void AgregarMergeMandatos(
    StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- ACTUALIZACIÓN / INSERCIÓN DE HISTÓRICOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine(@"
        MERGE INTO TBL_HISTORICOS_MANDATOS T
        USING
        (
            SELECT
                R.FD_FECHA,
                M.FI_MANDATOID,
                R.FN_RENDIMIENTO
            FROM TMP_REND_CLIENTE_MANDATO R
            INNER JOIN TMP_MANDATOS_RESUELTOS M
                ON M.FC_CLIENTE = R.FC_CLIENTE
               AND M.FC_MANDATO = R.FC_MANDATO
        ) S
        ON
        (
               T.FI_MANDATOID = S.FI_MANDATOID
           AND T.FD_FECHA = S.FD_FECHA
        )
        WHEN MATCHED THEN
            UPDATE SET
                FN_DEUDADIA = S.FN_RENDIMIENTO
        WHEN NOT MATCHED THEN
            INSERT
            (
                FI_IARCHIVOID,
                FI_MANDATOID,
                FD_FECHA,
                FN_DEUDADIA,
                FI_IUALTA
            )
            VALUES
            (
                (
                    SELECT
                        NVL(MAX(FI_IARCHIVOID), 0) + 1
                    FROM TBL_HISTORICOS_MANDATOS
                ),
                S.FI_MANDATOID,
                S.FD_FECHA,
                S.FN_RENDIMIENTO,
                1
            );
        ");

            sb.AppendLine();
        }

        private void AgregarReporteMandatosNoEncontrados(
    StringBuilder sb)
        {
            sb.AppendLine("-- ============================================================");
            sb.AppendLine("-- REGISTROS NO PROCESADOS");
            sb.AppendLine("-- ============================================================");
            sb.AppendLine();

            sb.AppendLine("-- ------------------------------------------------------------");
            sb.AppendLine("-- 1. Cliente no encontrado");
            sb.AppendLine("-- ------------------------------------------------------------");

            sb.AppendLine(@"
        SELECT
            R.FC_CLIENTE,
            R.FC_MANDATO,
            R.FD_FECHA,
            R.FN_RENDIMIENTO
        FROM TMP_REND_CLIENTE_MANDATO R
        LEFT JOIN TMP_CLIENTES_RESUELTOS C
            ON C.FC_CLIENTE = R.FC_CLIENTE
        WHERE C.FI_CLIENTEID IS NULL
        ORDER BY
            R.FC_CLIENTE,
            R.FC_MANDATO,
            R.FD_FECHA;
        ");

            sb.AppendLine();

            sb.AppendLine("-- ------------------------------------------------------------");
            sb.AppendLine("-- 2. Cliente encontrado, pero Mandato no encontrado");
            sb.AppendLine("-- ------------------------------------------------------------");

            sb.AppendLine(@"
        SELECT
            R.FC_CLIENTE,
            C.FI_CLIENTEID,
            R.FC_MANDATO,
            R.FD_FECHA,
            R.FN_RENDIMIENTO
        FROM TMP_REND_CLIENTE_MANDATO R
        INNER JOIN TMP_CLIENTES_RESUELTOS C
            ON C.FC_CLIENTE = R.FC_CLIENTE
        LEFT JOIN TMP_MANDATOS_RESUELTOS M
            ON M.FC_CLIENTE = R.FC_CLIENTE
           AND M.FC_MANDATO = R.FC_MANDATO
        WHERE M.FI_MANDATOID IS NULL
        ORDER BY
            R.FC_CLIENTE,
            R.FC_MANDATO,
            R.FD_FECHA;
        ");

            sb.AppendLine();
        }
    }
}
