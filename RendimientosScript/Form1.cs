using RendimientosScripts.Services;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace RendimientosScript
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            List<string> paises = new List<string> { "Fondos", "Fondos Benchmark", "Fondo-Series", "Mandatos" };

            comboBox1.DataSource = paises;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog1 = new OpenFileDialog();
            openFileDialog1.InitialDirectory = @"C:\";
            openFileDialog1.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls";
            openFileDialog1.FilterIndex = 1;
            openFileDialog1.RestoreDirectory = true;
            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                string selectedFile = openFileDialog1.FileName;
                Console.WriteLine("Selected file: " + selectedFile);
                var excelReader = new ExcelReaderService();
                var mapper = new RendimientosMapperService();
                var scriptGenerator = new ScriptGeneratorService();
                var excelValidator = new ExcelValidationService();
                try
                {
                    switch (comboBox1.SelectedItem.ToString())
                    {
                        case "Fondos":
                            // ============================================================
                            // FONDOS
                            // ============================================================
                            using (var workbook = excelReader.AbrirExcel(selectedFile))
                            {
                                var worksheet = workbook.Worksheets.First();
                                // 1. Validar estructura.
                                if (!excelValidator.ValidarFormatoFondos(
                                    worksheet,
                                    out List<string> errores))
                                {
                                    MessageBox.Show($"El archivo no tiene el formato esperado: \n {string.Join("\n", errores)}");
                                    return;
                                }
                                var tablaDestino = "TBL_RENDIMIENTO_GESTIONFONDO";

                                var resultado = mapper.MapearFondos(
                                    worksheet,
                                    Path.GetFileName(selectedFile));

                                Console.WriteLine("===== FONDOS =====");
                                Console.WriteLine(
                                    $"Registros válidos: {resultado.Registros.Count}");
                                Console.WriteLine(
                                    $"Registros descartados: {resultado.Descartados.Count}");

                                foreach (var item in resultado.Registros.Take(10))
                                {
                                    Console.WriteLine(
                                        $"{item.Fecha:dd/MM/yyyy} | " +
                                        $"{item.Fondo} | " +
                                        $"{item.Rendimiento}");
                                }

                                Console.WriteLine("Generando script...");

                                string script = scriptGenerator
                                    .GenerarScriptFondosHistoricos(
                                        resultado.Registros, tablaDestino);

                                string carpetaSalida =
                                    Path.Combine(
                                        AppContext.BaseDirectory,
                                        "Scripts");

                                Directory.CreateDirectory(carpetaSalida);
                                var bench = tablaDestino == "tbl_rendimiento_benchmark" ? "Benchmark" : "";
                                string nombreArchivo =
                                    $"Migracion_FondosHistoricos{bench}_" +
                                    $"{DateTime.Now:yyyyMMdd_HHmmss}.sql";

                                string rutaSalida =
                                    Path.Combine(
                                        carpetaSalida,
                                        nombreArchivo);

                                File.WriteAllText(
                                    rutaSalida,
                                    script,
                                    System.Text.Encoding.UTF8);

                                Console.WriteLine();
                                Console.WriteLine("========================================");
                                Console.WriteLine("SCRIPT GENERADO");
                                MessageBox.Show($"SCRIPT GENERADO en: {rutaSalida}");
                                Console.WriteLine("========================================");
                                Console.WriteLine(rutaSalida);
                            }
                            break;
                        case "Fondos Benchmark":
                            // ============================================================
                            // FONDOS
                            // ============================================================
                            using (var workbook = excelReader.AbrirExcel(selectedFile))
                            {
                                var worksheet = workbook.Worksheets.First();

                                // 1. Validar estructura.
                                if (!excelValidator.ValidarFormatoFondos(
                                    worksheet,
                                    out List<string> errores))
                                {
                                    MessageBox.Show($"El archivo no tiene el formato esperado: \n {string.Join("\n", errores)}");
                                    return;
                                }

                                var tablaDestino = "tbl_rendimiento_benchmark";

                                var resultado = mapper.MapearFondos(
                                    worksheet,
                                    Path.GetFileName(selectedFile));

                                Console.WriteLine("===== FONDOS =====");
                                Console.WriteLine(
                                    $"Registros válidos: {resultado.Registros.Count}");
                                Console.WriteLine(
                                    $"Registros descartados: {resultado.Descartados.Count}");

                                foreach (var item in resultado.Registros.Take(10))
                                {
                                    Console.WriteLine(
                                        $"{item.Fecha:dd/MM/yyyy} | " +
                                        $"{item.Fondo} | " +
                                        $"{item.Rendimiento}");
                                }

                                Console.WriteLine("Generando script...");

                                string script = scriptGenerator
                                    .GenerarScriptFondosHistoricos(
                                        resultado.Registros, tablaDestino);

                                string carpetaSalida =
                                    Path.Combine(
                                        AppContext.BaseDirectory,
                                        "Scripts");

                                Directory.CreateDirectory(carpetaSalida);
                                var bench = tablaDestino == "tbl_rendimiento_benchmark" ? "Benchmark" : "";
                                string nombreArchivo =
                                    $"Migracion_FondosHistoricos{bench}_" +
                                    $"{DateTime.Now:yyyyMMdd_HHmmss}.sql";

                                string rutaSalida =
                                    Path.Combine(
                                        carpetaSalida,
                                        nombreArchivo);

                                File.WriteAllText(
                                    rutaSalida,
                                    script,
                                    System.Text.Encoding.UTF8);

                                Console.WriteLine();
                                Console.WriteLine("========================================");
                                Console.WriteLine("SCRIPT GENERADO");
                                MessageBox.Show($"SCRIPT GENERADO en: {rutaSalida}");
                                Console.WriteLine("========================================");
                                Console.WriteLine(rutaSalida);
                            }
                            break;
                        case "Fondo-Series":
                            // ============================================================
                            // FONDO SERIES
                            // ============================================================
                            using (var workbook = excelReader.AbrirExcel(selectedFile))
                            {
                                var worksheet = workbook.Worksheets.First();

                                // 1. Validar estructura.
                                if (!excelValidator.ValidarFormatoFondoSeries(
                                    worksheet,
                                    out List<string> errores))
                                {
                                    MessageBox.Show($"El archivo no tiene el formato esperado: \n {string.Join("\n", errores)}");
                                    return;
                                }

                                var resultado = mapper.MapearFondoSeries(
                                    worksheet,
                                    Path.GetFileName(selectedFile));

                                Console.WriteLine();
                                Console.WriteLine("===== FONDO SERIES =====");
                                Console.WriteLine(
                                    $"Registros válidos: {resultado.Registros.Count}");
                                Console.WriteLine(
                                    $"Registros descartados: {resultado.Descartados.Count}");

                                foreach (var item in resultado.Registros.Take(10))
                                {
                                    Console.WriteLine(
                                        $"{item.Fecha:dd/MM/yyyy} | " +
                                        $"{item.Fondo} | " +
                                        $"{item.Serie} | " +
                                        $"{item.Rendimiento}");
                                }

                                Console.WriteLine("Generando script...");

                                string script = scriptGenerator
                                    .GenerarScriptFondoSeries(
                                        resultado.Registros);

                                string carpetaSalida =
                                    Path.Combine(
                                        AppContext.BaseDirectory,
                                        "Scripts");

                                Directory.CreateDirectory(carpetaSalida);
                                string nombreArchivo =
                                    $"Migracion_FondoSeriesHistoricos_" +
                                    $"{DateTime.Now:yyyyMMdd_HHmmss}.sql";

                                string rutaSalida =
                                    Path.Combine(
                                        carpetaSalida,
                                        nombreArchivo);

                                File.WriteAllText(
                                    rutaSalida,
                                    script,
                                    System.Text.Encoding.UTF8);

                                Console.WriteLine();
                                Console.WriteLine("========================================");
                                Console.WriteLine("SCRIPT GENERADO");
                                MessageBox.Show($"SCRIPT GENERADO en: {rutaSalida}");
                                Console.WriteLine("========================================");
                                Console.WriteLine(rutaSalida);
                            }
                            break;
                        case "Mandatos":
                            // ============================================================
                            // CLIENTES / MANDATOS
                            // ============================================================
                            using (var workbook = excelReader.AbrirExcel(selectedFile))
                            {
                                var worksheet = workbook.Worksheets.First();

                                // 1. Validar estructura.
                                if (!excelValidator.ValidarFormatoMandatos(
                                    worksheet,
                                    out List<string> errores))
                                {
                                    MessageBox.Show($"El archivo no tiene el formato esperado: \n {string.Join("\n", errores)}");
                                    return;
                                }

                                var resultado = mapper.MapearClientesMandatos(
                                    worksheet,
                                    Path.GetFileName(selectedFile));

                                Console.WriteLine();
                                Console.WriteLine("===== CLIENTES / MANDATOS =====");
                                Console.WriteLine(
                                    $"Registros válidos: {resultado.Registros.Count}");
                                Console.WriteLine(
                                    $"Registros descartados: {resultado.Descartados.Count}");

                                foreach (var item in resultado.Registros.Take(10))
                                {
                                    Console.WriteLine(
                                        $"{item.Fecha:dd/MM/yyyy} | " +
                                        $"{item.Cliente} | " +
                                        $"{item.Mandato} | " +
                                        $"{item.Rendimiento}");
                                }

                                Console.WriteLine("Generando script...");

                                string script = scriptGenerator
                                    .GenerarScriptMandatos(
                                        resultado.Registros);

                                string carpetaSalida =
                                    Path.Combine(
                                        AppContext.BaseDirectory,
                                        "Scripts");

                                Directory.CreateDirectory(carpetaSalida);
                                string nombreArchivo =
                                    $"Migracion_MandatosHistoricos_" +
                                    $"{DateTime.Now:yyyyMMdd_HHmmss}.sql";

                                string rutaSalida =
                                    Path.Combine(
                                        carpetaSalida,
                                        nombreArchivo);

                                File.WriteAllText(
                                    rutaSalida,
                                    script,
                                    System.Text.Encoding.UTF8);

                                Console.WriteLine();
                                Console.WriteLine("========================================");
                                Console.WriteLine("SCRIPT GENERADO");
                                MessageBox.Show($"SCRIPT GENERADO en: {rutaSalida}");
                                Console.WriteLine("========================================");
                                Console.WriteLine(rutaSalida);
                            }
                            break;
                        default:
                            break;
                    }

                }
                catch (Exception ex)
                {
                    Console.WriteLine();
                    Console.WriteLine("================================");
                    Console.WriteLine("ERROR");
                    Console.WriteLine("================================");
                    Console.WriteLine(ex.Message);

                    if (ex.InnerException != null)
                    {
                        Console.WriteLine();
                        Console.WriteLine("Detalle:");
                        Console.WriteLine(ex.InnerException.Message);
                    }
                }


            }
        }
    }
}
