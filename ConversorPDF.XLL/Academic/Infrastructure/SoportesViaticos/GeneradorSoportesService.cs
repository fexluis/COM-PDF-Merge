using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using ConversorPDF.XLL.Core.Helpers;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Orquestador de generación de soportes CUM (Word) e INF (Excel) desde la hoja CONSULTAS.
    /// </summary>
    internal sealed class GeneradorSoportesService
    {
        private readonly string _templatesDir;

        public GeneradorSoportesService(string templatesDir)
        {
            _templatesDir = templatesDir;
        }

        public ResultadoSoportes Ejecutar(dynamic wb, OpcionesSoportes op, Action<int, int> progreso)
        {
            op = op ?? new OpcionesSoportes();

            string detalleRecursos;
            if (!SoportesCatalogo.ValidarRecursos(_templatesDir, out detalleRecursos))
            {
                throw new InvalidOperationException(detalleRecursos);
            }

            var resultado = new ResultadoSoportes();

            List<SoporteFila> todas = SoportesConsultas.LeerFilas(wb);
            resultado.Leidas = todas.Count;
            var pendientes = new List<SoporteFila>();

            foreach (SoporteFila f in todas)
            {
                MotivoDescarte motivo = f.EvaluarFiltro(op);
                switch (motivo)
                {
                    case MotivoDescarte.OtraFila:
                        resultado.NoSeleccionadas++;
                        continue;
                    case MotivoDescarte.FechaInvalida:
                        resultado.FechaInvalida++;
                        continue;
                    case MotivoDescarte.FueraDeRango:
                    case MotivoDescarte.CdpDistinto:
                        resultado.FueraDeRango++;
                        continue;
                }

                if (f.RequiereCum || f.RequiereInf)
                {
                    pendientes.Add(f);
                    continue;
                }

                if (!string.IsNullOrEmpty(f.Informe) && !EsEstadoIgnorado(f.Informe))
                {
                    LoggerHelper.Warning("Fila " + f.Fila + " con estado desconocido en INFORMES: '" + f.Informe + "'");
                }
            }

            PlanSoportesResultado plan = PlanSoportes.Construir(pendientes);
            var reservados = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (KeyValuePair<SoporteFila, MotivoPlan> d in plan.Descartadas)
            {
                if (d.Key.RequiereInf)
                {
                    RegistrarDescarte(d.Key, TipoSoporte.Inf, d.Value, resultado);
                }
                if (d.Key.RequiereCum)
                {
                    RegistrarDescarte(d.Key, TipoSoporte.Cum, d.Value, resultado);
                }
            }

            if (plan.Viables.Count == 0)
            {
                resultado.CarpetaSalida = string.Empty;
                if (pendientes.Count > 0)
                {
                    resultado.MensajeCorrida = "ninguna fila es generable: "
                        + plan.DescartadasPorPlantilla + " sin plantilla, "
                        + plan.DescartadasPorDatos + " con datos incompletos";
                    LoggerHelper.Warning("Soportes: " + resultado.MensajeCorrida);
                    EscribirLogCsv(resultado.CarpetaSalida, resultado);
                }
                return resultado;
            }

            string carpeta = string.Empty;
            int total = plan.Viables.Count;
            int actual = 0;

            string impresoraPrevia = SoporteImpresora.Actual();
            string impresoraActiva = SoporteImpresora.Fijar(null);
            if (impresoraActiva == null)
            {
                LoggerHelper.Warning("No se encontró impresora virtual (Print to PDF/XPS/Fax); la exportación puede tardar o colgarse.");
            }

            try
            {
                carpeta = SoportesFactory.CarpetaSalidaNueva();
                resultado.CarpetaSalida = carpeta;

                // Pasada 1: INF (Excel)
                try
                {
                    var tareasInf = plan.Viables.Where(t => t.Value == TipoSoporte.Inf).ToList();
                    if (tareasInf.Count > 0)
                    {
                        string rutaXlsx = Path.Combine(_templatesDir, SoportesConstants.PLANTILLA_XLSX);
                        using (var excel = new PlantillaExcelInf(rutaXlsx))
                        {
                            foreach (KeyValuePair<SoporteFila, TipoSoporte> item in tareasInf)
                            {
                                ProcesarItem(item.Key, TipoSoporte.Inf, carpeta, op, reservados, resultado,
                                    (fila, doc, hoja, rutaPdf) => excel.Generar(fila, hoja, rutaPdf));
                                actual++;
                                progreso?.Invoke(actual, total);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    RegistrarFalloGlobal(resultado, SoportesConstants.TIPO_INF, ex);
                }

                // Pasada 2: CUM (Word)
                try
                {
                    var tareasCum = plan.Viables.Where(t => t.Value == TipoSoporte.Cum).ToList();
                    if (tareasCum.Count > 0)
                    {
                        using (var word = new PlantillaWordCum())
                        {
                            foreach (KeyValuePair<SoporteFila, TipoSoporte> item in tareasCum)
                            {
                                ProcesarItem(item.Key, TipoSoporte.Cum, carpeta, op, reservados, resultado,
                                    (fila, doc, hoja, rutaPdf) =>
                                    {
                                        string rutaDoc = Path.Combine(_templatesDir, doc);
                                        word.Generar(rutaDoc, fila, rutaPdf);
                                    });
                                actual++;
                                progreso?.Invoke(actual, total);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    RegistrarFalloGlobal(resultado, SoportesConstants.TIPO_CUM, ex);
                }
            }
            catch (Exception ex)
            {
                RegistrarFalloGlobal(resultado, "CORRIDA", ex);
            }
            finally
            {
                SoporteImpresora.Restaurar(impresoraPrevia);
                if (impresoraActiva != null)
                {
                    LoggerHelper.Info("Impresora restaurada a: " + (impresoraPrevia ?? "(desconocida)"));
                }
                EscribirLogCsv(carpeta, resultado);
            }

            return resultado;
        }

        private static void RegistrarFalloGlobal(ResultadoSoportes r, string pasada, Exception ex)
        {
            LoggerHelper.Error("Fallo en la pasada " + pasada + " (se conservan los PDF ya generados)", ex);
            r.ErroresDocumentos++;
            string detalle = pasada + ": " + ex.Message;
            r.MensajeCorrida = string.IsNullOrEmpty(r.MensajeCorrida) ? detalle : r.MensajeCorrida + " | " + detalle;
            r.Detalles.Add(new ResultadoSoporte
            {
                Fila = 0,
                EsGlobal = true,
                Estado = "ERROR_GLOBAL",
                Mensaje = detalle
            });
        }

        private static void RegistrarDescarte(
            SoporteFila fila,
            TipoSoporte tipo,
            MotivoPlan motivo,
            ResultadoSoportes resultado)
        {
            if (motivo == MotivoPlan.SinPlantilla)
            {
                resultado.SinPlantilla++;
                resultado.Detalles.Add(new ResultadoSoporte
                {
                    Fila = fila.Fila,
                    Tipo = tipo,
                    Estado = "SIN_PLANTILLA",
                    Mensaje = "Director sin plantilla: '" + fila.Director + "'"
                });
            }
            else
            {
                resultado.ErroresDocumentos++;
                resultado.Detalles.Add(new ResultadoSoporte
                {
                    Fila = fila.Fila,
                    Tipo = tipo,
                    Estado = "ERROR",
                    Mensaje = fila.Validar()
                });
            }
            resultado.FilasConProblema.Add(fila.Fila);
        }

        private static void ProcesarItem(
            SoporteFila fila,
            TipoSoporte tipo,
            string carpeta,
            OpcionesSoportes op,
            HashSet<string> reservados,
            ResultadoSoportes resultado,
            Action<SoporteFila, string, string, string> generar)
        {
            if (generar == null)
            {
                throw new ArgumentNullException(nameof(generar));
            }

            string tipoTexto = tipo == TipoSoporte.Cum ? SoportesConstants.TIPO_CUM : SoportesConstants.TIPO_INF;

            string doc;
            string hoja;
            if (!fila.TryObtenerPlantilla(out doc, out hoja))
            {
                RegistrarDescarte(fila, tipo, MotivoPlan.SinPlantilla, resultado);
                return;
            }

            string rutaPdf = ResolverRutaUnica(carpeta, SoporteTexto.NombrePdf(fila, tipoTexto), reservados);

            if (!op.Sobrescribir && File.Exists(rutaPdf))
            {
                resultado.Omitidos++;
                resultado.Detalles.Add(new ResultadoSoporte
                {
                    Fila = fila.Fila,
                    Tipo = tipo,
                    Pdf = rutaPdf,
                    Estado = "OMITIDO_EXISTE",
                    Mensaje = "El archivo ya existía."
                });
                return;
            }

            try
            {
                generar(fila, doc, hoja, rutaPdf);

                var info = new FileInfo(rutaPdf);
                if (!info.Exists || info.Length < SoportesConstants.TAMANO_MINIMO_PDF)
                {
                    throw new InvalidOperationException("El PDF generado es inválido o demasiado pequeño.");
                }

                resultado.Generados++;
                if (tipo == TipoSoporte.Cum) resultado.GeneradosCum++;
                else resultado.GeneradosInf++;

                resultado.Detalles.Add(new ResultadoSoporte
                {
                    Fila = fila.Fila,
                    Tipo = tipo,
                    Pdf = rutaPdf,
                    Estado = "GENERADO",
                    Mensaje = "OK"
                });
            }
            catch (Exception ex)
            {
                try
                {
                    if (File.Exists(rutaPdf))
                    {
                        File.Delete(rutaPdf);
                    }
                }
                catch
                {
                    // Ignorar fallo al limpiar PDF parcial.
                }

                LoggerHelper.Error("Error generando " + tipoTexto + " fila " + fila.Fila, ex);
                resultado.ErroresDocumentos++;
                resultado.FilasConProblema.Add(fila.Fila);
                resultado.Detalles.Add(new ResultadoSoporte
                {
                    Fila = fila.Fila,
                    Tipo = tipo,
                    Pdf = rutaPdf,
                    Estado = "ERROR",
                    Mensaje = ex.Message
                });
            }
        }

        private static string ResolverRutaUnica(string carpeta, string nombreArchivo, HashSet<string> reservados)
        {
            string candidato = Path.Combine(carpeta, nombreArchivo);
            if (reservados.Add(candidato))
            {
                return candidato;
            }

            string baseNombre = Path.GetFileNameWithoutExtension(nombreArchivo);
            string ext = Path.GetExtension(nombreArchivo);

            for (int i = 1; i <= 999; i++)
            {
                string sufijo = "_" + i.ToString("00");
                string alt = Path.Combine(carpeta, baseNombre + sufijo + ext);
                if (reservados.Add(alt))
                {
                    return alt;
                }
            }

            return Path.Combine(carpeta, baseNombre + "_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ext);
        }

        private static bool EsEstadoIgnorado(string informe)
        {
            for (int i = 0; i < SoportesConstants.ESTADOS_IGNORADOS.Length; i++)
            {
                if (string.Equals(informe, SoportesConstants.ESTADOS_IGNORADOS[i], StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private static void EscribirLogCsv(string carpeta, ResultadoSoportes r)
        {
            if (r == null)
            {
                return;
            }

            string destino = string.IsNullOrEmpty(carpeta) ? LoggerHelper.GetLogPath() : carpeta;
            if (string.IsNullOrEmpty(destino))
            {
                return;
            }

            string nombre = string.IsNullOrEmpty(carpeta)
                ? "log_soportes_sin_salida.csv"
                : "log_soportes.csv";

            try
            {
                string rutaCsv = Path.Combine(destino, nombre);
                var sb = new StringBuilder();
                sb.AppendLine("Fila;Tipo;Estado;Pdf;Mensaje");

                foreach (ResultadoSoporte d in r.Detalles)
                {
                    string tipo = d.EsGlobal
                        ? "GLOBAL"
                        : (d.Tipo == TipoSoporte.Cum ? SoportesConstants.TIPO_CUM : SoportesConstants.TIPO_INF);
                    sb.Append(d.Fila).Append(';')
                      .Append(CsvEscapar(tipo)).Append(';')
                      .Append(CsvEscapar(d.Estado)).Append(';')
                      .Append(CsvEscapar(d.Pdf)).Append(';')
                      .AppendLine(CsvEscapar(d.Mensaje));
                }

                sb.AppendLine();
                sb.AppendLine("\"RESUMEN\";\"\";\"\";\"\";\"\"");
                sb.AppendLine("\"leidas\";" + r.Leidas + ";\"\";\"\";\"\"");
                sb.AppendLine("\"no seleccionadas\";" + r.NoSeleccionadas + ";\"\";\"\";\"\"");
                sb.AppendLine("\"fuera de rango\";" + r.FueraDeRango + ";\"\";\"\";\"\"");
                sb.AppendLine("\"fecha invalida\";" + r.FechaInvalida + ";\"\";\"\";\"\"");
                sb.AppendLine("\"generados\";" + r.Generados + ";\"\";\"\";\"\"");
                sb.AppendLine("\"generados CUM\";" + r.GeneradosCum + ";\"\";\"\";\"\"");
                sb.AppendLine("\"generados INF\";" + r.GeneradosInf + ";\"\";\"\";\"\"");
                sb.AppendLine("\"omitidos\";" + r.Omitidos + ";\"\";\"\";\"\"");
                sb.AppendLine("\"sin plantilla\";" + r.SinPlantilla + ";\"\";\"\";\"\"");
                sb.AppendLine("\"errores filas\";" + r.ErroresFilas + ";\"\";\"\";\"\"");
                sb.AppendLine("\"errores documentos\";" + r.ErroresDocumentos + ";\"\";\"\";\"\"");
                sb.AppendLine("\"filas afectadas\";" + r.FilasAfectadas + ";\"\";\"\";\"\"");

                File.WriteAllText(rutaCsv, sb.ToString(), new UTF8Encoding(true));
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning("No se pudo escribir log_soportes.csv: " + ex.Message);
            }
        }

        private static string CsvEscapar(string texto)
        {
            string v = (texto ?? string.Empty).Replace("\"", "\"\"").Replace("\r", " ").Replace("\n", " ");
            return "\"" + v + "\"";
        }
    }
}
