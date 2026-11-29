using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Interfaces;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Core.Helpers;

namespace ConversorPDF.XLL.Academic.Application.Services.Genetica
{
    /// <summary>
    /// Reparador dedicado de secuencia curricular R6 (Fase 2369, Fase 2372, Fase 2373, Fase 2376, Fase 2378, Fase 2380, Fase 2381, Fase 2384, Fase 2385, Fase 2386):
    /// secuencia la cadena de carril con planificador determinista, re-ranura hacia aulas alternativas programables con cupo
    /// o desplaza la asignatura corta tras el bloque de conflicto.
    /// </summary>
    internal sealed class AgReparadorR6
    {
        public const int MaxIntentos = 12;
        public const int MaxTiempoMs = 2000;

        public static AgIndividuo Reparar(AgIndividuo campeon, AgContexto contexto, IAgEvaluadorAptitud evaluador)
        {
            var res = Ejecutar(campeon, contexto, evaluador);
            return (res != null && res.HuboMejora && res.Individuo != null) ? res.Individuo : campeon;
        }

        public static AgResultadoReparacionR6 Ejecutar(
            AgIndividuo campeon, AgContexto contexto, IAgEvaluadorAptitud evaluadorAptitud)
        {
            var resultado = new AgResultadoReparacionR6
            {
                Individuo = campeon,
                HardPre = campeon?.HardViolations ?? 0,
                HardPost = campeon?.HardViolations ?? 0
            };

            if (campeon?.Genes == null || contexto == null || evaluadorAptitud == null) return resultado;
            if (campeon.HardViolations <= 0) return resultado;

            var sw = Stopwatch.StartNew();
            var actual = campeon;
            int intentos = 0;
            int aceptados = 0;
            var visitados = new HashSet<string>(StringComparer.Ordinal);

            try
            {
                while (aceptados < MaxIntentos && sw.ElapsedMilliseconds < MaxTiempoMs)
                {
                    // Reset integral de telemetría por iteración (Fase 2378, Fase 2381, Fase 2386)
                    resultado.Motivo = string.Empty;
                    resultado.MotivoReranuracion = string.Empty;
                    resultado.SemanasRequeridas = 0;
                    resultado.SemanasDisponibles = 0;

                    var pares = DetectarPares(actual);
                    if (pares.Count == 0) break;

                    bool mejoraEnIteracion = false;

                    // 1) Planificar la cadena completa por carril único (Fase 2372, Fase 2381)
                    var carrilesUnicos = pares
                        .Select(p => new { p.Cohorte, p.Carril })
                        .Distinct()
                        .ToList();

                    foreach (var carrilObj in carrilesUnicos)
                    {
                        if (aceptados >= MaxIntentos || sw.ElapsedMilliseconds >= MaxTiempoMs || intentos >= MaxIntentos) break;

                        intentos++;
                        var plan = AgPlanificadorCarril.Planificar(actual, contexto, carrilObj.Cohorte, carrilObj.Carril);

                        // FASE 2445 / FASE 2450 / FASE 2458 / FASE 2533: Resolver ventana y partición ampliada fuera del if para permitir rebalanceo tanto en fallo como en planSinMejora
                        string ventanaCarril = carrilObj.Carril.Contains("|") ? carrilObj.Carril.Split('|')[1] : carrilObj.Carril;
                        string siguienteVentana = AgEscaleraVentanas.Siguiente(ventanaCarril);
                        IReadOnlyList<IReadOnlyList<AgRanura>> particionAmp = null;

                        // FASE 2445 / FASE 2450 / FASE 2458: Si devuelve SIN_FECHAS o CAPACIDAD, reintentar con ventana ampliada para el carril aplicando catálogo
                        if (!plan.Factible && (plan.Motivo == "SIN_FECHAS" || plan.Motivo == "CAPACIDAD"))
                        {
                            if (!string.IsNullOrEmpty(siguienteVentana) && !string.Equals(siguienteVentana, ventanaCarril, StringComparison.OrdinalIgnoreCase))
                            {
                                var genCarril = actual.Genes.FirstOrDefault(g => g.EsVacante == 0 &&
                                    string.Equals(AgCalendarioConflictos.Cohorte(g), carrilObj.Cohorte, StringComparison.Ordinal) &&
                                    string.Equals(AgCarriles.ClaveCarril(g), carrilObj.Carril, StringComparison.Ordinal));
                                var aulaCarril = genCarril != null && contexto.Aulas != null
                                    ? contexto.Aulas.FirstOrDefault(a => a.Id == genCarril.IdAula)
                                    : null;
                                string jornada = aulaCarril?.Jornada;
                                double unidad = 4.0;
                                var ranurasAmp = AgRanuras.PorVentana(siguienteVentana, contexto.Bloques, jornada, unidad);
                                var patronesCarril = new List<string> { carrilObj.Carril, ventanaCarril };
                                var opcionAmp = AgOpcionesParticion.Resolver(siguienteVentana, ranurasAmp, patronesCarril);
                                string opcionTxt = opcionAmp?.CarrilesTexto ?? "directo";
                                particionAmp = opcionAmp?.Carriles;

                                LoggerHelper.Info(
                                    $"[AG-REPARACION-R6] carril={carrilObj.Carril} req={plan.SesionesRequeridas} disp={plan.SesionesDisponibles} → ampliarVentana={siguienteVentana} opcion={opcionTxt}");
                                plan = AgPlanificadorCarril.Planificar(
                                    actual, contexto, carrilObj.Cohorte, carrilObj.Carril, siguienteVentana, particionAmp);
                            }
                        }

                        // FASE 2534: Evaluar aptitud del candidato planificado antes de comparar violaciones HARD
                        if (plan.Factible && plan.Individuo != null)
                        {
                            plan.Individuo.Estado = AgEstadoIndividuo.NoEvaluado;
                            evaluadorAptitud.EvaluarAptitud(plan.Individuo, contexto, forzar: true, incluirDetalleJson: true);
                        }

                        // FASE 2452 / FASE 2458 / FASE 2530 / FASE 2533: Si tras ampliar la ventana persiste CAPACIDAD o SIN_FECHAS, o el plan es factible sin reducción de HARD, intentar rebalanceo
                        bool planSinMejora = plan.Factible &&
                            plan.Individuo != null &&
                            plan.Individuo.HardViolations >= actual.HardViolations;

                        // FASE 2538: Registrar planSinMejora en resultado.Detalle para trazabilidad y pruebas
                        if (planSinMejora)
                        {
                            resultado.Detalle.Add(
                                $"[AG-REPARACION-R6] planSinMejora carril={carrilObj.Carril} " +
                                $"hardPlan={plan.Individuo.HardViolations} hardActual={actual.HardViolations}");
                            LoggerHelper.Info(
                                $"[AG-REPARACION-R6] planSinMejora=true carril={carrilObj.Carril} hard={plan.Individuo.HardViolations} actual={actual.HardViolations}");
                        }

                        if ((!plan.Factible && (plan.Motivo == "SIN_FECHAS" || plan.Motivo == "CAPACIDAD")) || planSinMejora)
                        {
                            var (candReb, carrilDestino, idVictima) = IntentarRebalancearCarril(
                                actual, contexto, carrilObj.Cohorte, carrilObj.Carril, plan.SesionesRequeridas, plan.SesionesDisponibles);
                            if (candReb != null && !string.IsNullOrWhiteSpace(carrilDestino) && carrilDestino.Contains("|"))
                            {
                                candReb.Estado = AgEstadoIndividuo.NoEvaluado;
                                evaluadorAptitud.EvaluarAptitud(candReb, contexto, forzar: true, incluirDetalleJson: true);
                                if (candReb.HardViolations < actual.HardViolations)
                                {
                                    // FASE 2477 / FASE 2482 / FASE 2517 / FASE 2521 / FASE 2527: Extraer patrón del carril destino con precedencia sobre la ventana de origen
                                    int idAulaDest = int.TryParse(carrilDestino.Split('|')[0], out int idA) ? idA : 0;
                                    var aulaDest = contexto.Aulas?.FirstOrDefault(a => a.Id == idAulaDest);

                                    string patronDestino = carrilDestino.Contains("|") ? carrilDestino.Split('|')[1] : null;
                                    string ventanaDestino = !string.IsNullOrEmpty(patronDestino)
                                        ? patronDestino
                                        : (!string.IsNullOrEmpty(siguienteVentana) && !string.Equals(siguienteVentana, ventanaCarril, StringComparison.OrdinalIgnoreCase)
                                            ? siguienteVentana
                                            : (aulaDest?.DiasVentana ?? ventanaCarril));

                                    double unidad = 4.0;
                                    var ranurasDest = AgRanuras.PorVentana(
                                        ventanaDestino, contexto.Bloques, aulaDest?.Jornada, unidad);
                                    var opcionDest = AgOpcionesParticion.Resolver(
                                        ventanaDestino, ranurasDest, new[] { carrilDestino });

                                    // FASE 2522 / FASE 2525: Rebalanceo requiere ranuras destino válidas; si no hay partición multi-carril, fallback a carril único
                                    if (ranurasDest == null || ranurasDest.Count == 0)
                                    {
                                        LoggerHelper.Warning(
                                            $"[AG-REPARACION-R6] rebalanceo sin ranuras destino carril={carrilDestino} ventana={ventanaDestino}");
                                        continue;
                                    }

                                    IReadOnlyList<IReadOnlyList<AgRanura>> particionDestino;
                                    if (opcionDest?.Carriles != null)
                                    {
                                        particionDestino = opcionDest.Carriles;
                                    }
                                    else
                                    {
                                        // Carril único: usar sus propias ranuras como partición
                                        particionDestino = new[] { ranurasDest };
                                    }

                                    var planReb = AgPlanificadorCarril.Planificar(
                                        candReb, contexto, carrilObj.Cohorte, carrilDestino, ventanaDestino, particionDestino);

                                    if (planReb.Factible && planReb.Individuo != null)
                                    {
                                        plan = planReb;
                                        // FASE 2535 / FASE 2543 / FASE 2549: Registrar detalle explícito de rebalanceo exitoso con victima
                                        resultado.Detalle.Add(
                                            $"[AG-REPARACION-R6] rebalanceo carrilOrigen={carrilObj.Carril} carrilDestino={carrilDestino} victima={idVictima} " +
                                            $"req={planReb.SesionesRequeridas} disp={planReb.SesionesDisponibles}");
                                    }
                                    else
                                    {
                                        // FASE 2492 / FASE 2519 / FASE 2550: Registrar diagnóstico detallado con víctima y carril si el rebalanceo hacia carrilDestino no es factible
                                        resultado.Motivo = planReb.Motivo;
                                        resultado.Detalle.Add(
                                            $"[AG-REPARACION-R6] rebalanceo fallido origen={carrilObj.Carril} destino={carrilDestino} victima={idVictima} motivo={planReb.Motivo}");
                                        LoggerHelper.Info(
                                            $"[AG-REPARACION-R6] rebalanceo fallido carril={carrilDestino} victima={idVictima} " +
                                            $"motivo={planReb.Motivo} req={planReb.SesionesRequeridas} disp={planReb.SesionesDisponibles}");
                                    }
                                }
                            }
                        }

                        if (plan.Factible && plan.Individuo != null)
                        {
                            var cand = plan.Individuo;
                            if (cand.Vacantes <= actual.Vacantes && AgReparadorR5.Validar(cand, actual, contexto))
                            {
                                cand.Estado = AgEstadoIndividuo.NoEvaluado;
                                evaluadorAptitud.EvaluarAptitud(cand, contexto, forzar: true, incluirDetalleJson: true);

                                int hardAntes = actual.HardViolations;
                                if (cand.HardViolations < hardAntes)
                                {
                                    actual = cand;
                                    aceptados++;
                                    mejoraEnIteracion = true;
                                    resultado.Detalle.Add(
                                        $"[AG-REPARACION-R6] cohorte={carrilObj.Cohorte} carril={carrilObj.Carril} " +
                                        $"planificador hard {hardAntes}->{cand.HardViolations}");
                                    break;
                                }
                            }
                        }
                        else if (!string.IsNullOrEmpty(plan.Motivo))
                        {
                            resultado.Motivo = plan.Motivo;
                            resultado.SemanasRequeridas = plan.SemanasRequeridas;
                            resultado.SemanasDisponibles = plan.SemanasDisponibles;
                            LoggerHelper.Info(
                                $"[AG-REPARACION-R6] cohorte={carrilObj.Cohorte} carril={carrilObj.Carril} " +
                                $"motivo={plan.Motivo} req={plan.SemanasRequeridas} disp={plan.SemanasDisponibles} hard {actual.HardViolations}");
                        }
                    }

                    // 2) Si no hubo mejora por planificador, intentar re-ranuración hacia aulas alternativas (Fase 2372, Fase 2376, Fase 2380, Fase 2384, Fase 2385, Fase 2386)
                    if (!mejoraEnIteracion)
                    {
                        foreach (var par in pares)
                        {
                            if (aceptados >= MaxIntentos || sw.ElapsedMilliseconds >= MaxTiempoMs || intentos >= MaxIntentos) break;

                            var candidatosRe = GenerarReRanuracion(actual, contexto, par);
                            if (candidatosRe.Count == 0 && string.IsNullOrEmpty(resultado.MotivoReranuracion))
                            {
                                resultado.MotivoReranuracion = "SIN_VINCULO";
                            }

                            foreach (var cand in candidatosRe)
                            {
                                intentos++;
                                if (intentos >= MaxIntentos || sw.ElapsedMilliseconds >= MaxTiempoMs) break;

                                if (cand.Vacantes > actual.Vacantes) continue;
                                if (!AgReparadorR5.Validar(cand, actual, contexto)) continue;

                                cand.Estado = AgEstadoIndividuo.NoEvaluado;
                                evaluadorAptitud.EvaluarAptitud(cand, contexto, forzar: true, incluirDetalleJson: true);

                                int hardAntes = actual.HardViolations;
                                if (cand.HardViolations < hardAntes)
                                {
                                    actual = cand;
                                    aceptados++;
                                    mejoraEnIteracion = true;
                                    resultado.Detalle.Add(
                                        $"[AG-REPARACION-R6] cohorte={par.Cohorte} carril={par.Carril} " +
                                        $"reranuracion victima={par.Victima.Id} hard {hardAntes}->{cand.HardViolations}");
                                    break;
                                }
                            }

                            if (mejoraEnIteracion) break;
                        }
                    }

                    // 3) Fallback: mover tras el bloque en el mismo carril
                    if (!mejoraEnIteracion)
                    {
                        foreach (var par in pares)
                        {
                            if (aceptados >= MaxIntentos || sw.ElapsedMilliseconds >= MaxTiempoMs || intentos >= MaxIntentos) break;

                            var candidatos = GenerarCandidatos(actual, contexto, par);
                            foreach (var cand in candidatos)
                            {
                                intentos++;
                                if (intentos >= MaxIntentos || sw.ElapsedMilliseconds >= MaxTiempoMs) break;

                                if (cand.Vacantes > actual.Vacantes) continue;
                                if (!AgReparadorR5.Validar(cand, actual, contexto)) continue;

                                cand.Estado = AgEstadoIndividuo.NoEvaluado;
                                evaluadorAptitud.EvaluarAptitud(cand, contexto, forzar: true, incluirDetalleJson: true);

                                int hardAntes = actual.HardViolations;
                                if (cand.HardViolations >= hardAntes) continue;

                                actual = cand;
                                aceptados++;
                                mejoraEnIteracion = true;
                                resultado.Detalle.Add(
                                    $"[AG-REPARACION-R6] cohorte={par.Cohorte} carril={par.Carril} " +
                                    $"victima={par.Victima.Id} hard {hardAntes}->{cand.HardViolations}");
                                break;
                            }

                            if (mejoraEnIteracion) break;
                        }
                    }

                    if (!mejoraEnIteracion) break;

                    string estado = ConstruirEstado(actual);
                    if (!visitados.Add(estado)) break;
                }

                resultado.Intentos = intentos;
                resultado.HardPost = actual.HardViolations;
                if (aceptados > 0 && actual.HardViolations < campeon.HardViolations)
                {
                    resultado.HuboMejora = true;
                    resultado.Individuo = actual;
                    LoggerHelper.Info(
                        $"[AG-REPARACION-R6] Hard {resultado.HardPre}->{resultado.HardPost} " +
                        $"intentos={intentos} aceptados={aceptados} tiempo={sw.ElapsedMilliseconds}ms");
                }
                else
                {
                    resultado.HuboMejora = false;
                    resultado.Individuo = campeon;
                    resultado.HardPost = campeon.HardViolations;
                    LoggerHelper.Info(
                        $"[AG-REPARACION-R6] Rollback sin mejora: Hard {campeon.HardViolations} " +
                        $"intentos={intentos} tiempo={sw.ElapsedMilliseconds}ms");
                }

                return resultado;
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning($"[AG-REPARACION-R6] omitida: {ex.Message}");
                resultado.HuboMejora = false;
                resultado.Individuo = campeon;
                resultado.HardPost = campeon.HardViolations;
                resultado.Error = ex.Message;
                return resultado;
            }
        }

        private sealed class AsignaturaLane
        {
            public int Id;
            public DateTime Ini;
            public DateTime Fin;
            public int Sesiones;
            public bool EsFijo;
        }

        private sealed class ParR6
        {
            public string Cohorte;
            public string Carril;
            public AsignaturaLane A;
            public AsignaturaLane B;

            public AsignaturaLane Victima
            {
                get
                {
                    if (A.EsFijo && !B.EsFijo) return B;
                    if (B.EsFijo && !A.EsFijo) return A;
                    return A.Sesiones <= B.Sesiones ? A : B;
                }
            }

            public AsignaturaLane Otro => ReferenceEquals(Victima, A) ? B : A;
        }

        private static List<ParR6> DetectarPares(AgIndividuo ind)
        {
            var res = new List<ParR6>();
            if (ind?.Genes == null) return res;

            foreach (var co in ind.Genes.Where(g => g.EsVacante == 0)
                         .GroupBy(g => AgCalendarioConflictos.Cohorte(g)))
            {
                foreach (var lane in co.GroupBy(g => AgCarriles.ClaveCarril(g)))
                {
                    var asigs = lane.GroupBy(g => g.IdAsignatura)
                        .Select(a => new AsignaturaLane
                        {
                            Id = a.Key,
                            Ini = a.Min(x => x.FechaInicioEstimada ?? DateTime.MaxValue),
                            Fin = a.Max(x => x.FechaFinEstimada ?? DateTime.MinValue),
                            Sesiones = a.SelectMany(AgInventarioRanuras.FechasDeGen).Distinct().Count(),
                            EsFijo = a.Any(x => x.EsFijo == 1)
                        })
                        .OrderBy(a => a.Ini)
                        .ToList();

                    for (int i = 0; i < asigs.Count; i++)
                    {
                        for (int j = i + 1; j < asigs.Count; j++)
                        {
                            if (asigs[i].Ini < asigs[j].Fin && asigs[j].Ini < asigs[i].Fin)
                            {
                                res.Add(new ParR6 { Cohorte = co.Key, Carril = lane.Key, A = asigs[i], B = asigs[j] });
                            }
                        }
                    }
                }
            }

            return res;
        }

        private static List<AgIndividuo> GenerarReRanuracion(AgIndividuo actual, AgContexto ctx, ParR6 par)
        {
            var res = new List<AgIndividuo>();
            if (par.Victima != null && !par.Victima.EsFijo)
            {
                res = GenerarReRanuracionParaSujeto(actual, ctx, par.Cohorte, par.Carril, par.Victima);
            }
            if (res.Count == 0 && par.Otro != null && !par.Otro.EsFijo)
            {
                res = GenerarReRanuracionParaSujeto(actual, ctx, par.Cohorte, par.Carril, par.Otro);
            }
            return res;
        }

        private static (AgIndividuo Candidato, string CarrilDestino, int IdVictima) IntentarRebalancearCarril(
            AgIndividuo actual,
            AgContexto ctx,
            string cohorte,
            string carril,
            int req,
            int disp)
        {
            if (actual?.Genes == null || ctx == null) return (null, null, 0);

            var genesDelCarril = actual.Genes
                .Where(g => g.EsVacante == 0 &&
                    string.Equals(AgCalendarioConflictos.Cohorte(g), cohorte, StringComparison.Ordinal) &&
                    string.Equals(AgCarriles.ClaveCarril(g), carril, StringComparison.Ordinal))
                .ToList();

            var asignaturas = genesDelCarril
                .GroupBy(g => g.IdAsignatura)
                .Where(grp => !grp.Any(g => g.EsFijo == 1))
                .OrderBy(grp => grp.Count())
                .ToList();

            foreach (var grp in asignaturas)
            {
                var asig = new AsignaturaLane
                {
                    Id = grp.Key,
                    Ini = grp.Min(x => x.FechaInicioEstimada ?? DateTime.MaxValue),
                    Fin = grp.Max(x => x.FechaFinEstimada ?? DateTime.MinValue),
                    Sesiones = grp.SelectMany(AgInventarioRanuras.FechasDeGen).Distinct().Count(),
                    EsFijo = false
                };

                var candidatos = GenerarReRanuracionParaSujeto(actual, ctx, cohorte, carril, asig);
                foreach (var cand in candidatos)
                {
                    if (cand.Vacantes <= actual.Vacantes && AgReparadorR5.Validar(cand, actual, ctx))
                    {
                        var genMovido = cand.Genes.FirstOrDefault(g => g.EsVacante == 0 && g.IdAsignatura == asig.Id && string.Equals(AgCalendarioConflictos.Cohorte(g), cohorte, StringComparison.Ordinal));
                        if (genMovido == null) continue;
                        string carrilDestino = AgCarriles.ClaveCarril(genMovido);
                        // FASE 2482: Nunca retornar un carril destino inválido o "ALT" sin aula/clave normalizada
                        if (string.IsNullOrWhiteSpace(carrilDestino) || !carrilDestino.Contains("|")) continue;

                        LoggerHelper.Info(
                            $"[AG-REPARACION-R6] rebalanceo carrilOrigen={carril} carrilDestino={carrilDestino} victima={asig.Id} req={req} disp={disp}");
                        return (cand, carrilDestino, asig.Id);
                    }
                }
            }

            return (null, null, 0);
        }

        private static List<AgIndividuo> GenerarReRanuracionParaSujeto(
            AgIndividuo actual,
            AgContexto ctx,
            string cohorte,
            string carril,
            AsignaturaLane victima)
        {
            var res = new List<AgIndividuo>();
            if (victima == null || victima.EsFijo) return res;

            var genesV = actual.Genes
                .Where(g => g.EsVacante == 0 && g.IdAsignatura == victima.Id
                         && string.Equals(AgCalendarioConflictos.Cohorte(g), cohorte, StringComparison.Ordinal)
                         && string.Equals(AgCarriles.ClaveCarril(g), carril, StringComparison.Ordinal))
                .ToList();
            if (genesV.Count == 0) return res;

            int idAulaV = genesV[0].IdAula;
            var aulaV = ctx.Aulas?.FirstOrDefault(a => a.Id == idAulaV);

            // Filtrar estrictamente por Disponibilidad/Aprobación, Subunidad, IdPrograma, IdPeriodo y Sede compatible (Fase 2376, Fase 2380, Fase 2384)
            int idProgramaV = genesV[0].IdPrograma;
            var aulasCandidatas = (ctx.Aulas ?? new List<AgAula>())
                .Where(a => a.Id != idAulaV
                         && (a.Estado == AgEstadoAula.Disponible || a.Estado == AgEstadoAula.Aprobado)
                         && (aulaV == null || string.IsNullOrWhiteSpace(aulaV.Subunidad)
                             || string.Equals(a.Subunidad, aulaV.Subunidad, StringComparison.OrdinalIgnoreCase))
                         && (idProgramaV <= 0 || a.IdPrograma == idProgramaV)
                         && (aulaV == null || aulaV.IdPeriodo <= 0 || a.IdPeriodo == aulaV.IdPeriodo)
                         && (aulaV == null || aulaV.IdSede <= 0 || a.IdSede == aulaV.IdSede))
                .ToList();

            var diasVictima = genesV.Select(g => g.DiaSemana).Distinct().ToList();
            string patronReal = string.Join(",", diasVictima.OrderBy(d => d));

            foreach (var aulaAlt in aulasCandidatas)
            {
                // Validación estricta de vínculo destino en catálogo (Fase 2380)
                AgAulaAsignatura relDestino = null;
                if (ctx.AulaAsignaturaPorAulaAsig != null &&
                    ctx.AulaAsignaturaPorAulaAsig.TryGetValue((aulaAlt.Id, victima.Id), out var relExistente))
                {
                    relDestino = relExistente;
                }
                else if (ctx.AulaAsignaturas != null)
                {
                    relDestino = ctx.AulaAsignaturas.FirstOrDefault(aa => aa.IdAula == aulaAlt.Id && aa.IdAsignatura == victima.Id);
                }

                if (relDestino == null ||
                    string.Equals(relDestino.OrigenPatron, "LEGADO", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(relDestino.OrigenPatron, "FIJO", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                // Validación de días y subunidad exigidos por el vínculo destino (Fase 2388, Fase 2390)
                var diasVinculo = AgDiasVentana.Dias(relDestino.DiasPatron);
                if (diasVinculo.Count > 0 && !diasVictima.All(d => diasVinculo.Contains(d))) continue;
                if (!string.IsNullOrWhiteSpace(relDestino.Subunidad) && aulaAlt != null
                    && !string.Equals(relDestino.Subunidad, aulaAlt.Subunidad, StringComparison.OrdinalIgnoreCase)) continue;

                var diasAula = AgDiasVentana.Dias(aulaAlt.DiasVentana);
                if (!diasVictima.All(d => diasAula.Contains(d))) continue;

                // Calcular fechas válidas en aulaAlt
                var fechasValidasAlt = new List<DateTime>();
                if (ctx.Ventana != null && ctx.Ventana.FechaInicio <= ctx.Ventana.FechaFin)
                {
                    for (var d = ctx.Ventana.FechaInicio.Date; d <= ctx.Ventana.FechaFin.Date; d = d.AddDays(1))
                    {
                        int diaIso = AgInventarioRanuras.Iso(d);
                        if (diasAula.Contains(diaIso) && !ctx.EsFestivo(d))
                        {
                            fechasValidasAlt.Add(d);
                        }
                    }
                }

                if (fechasValidasAlt.Count == 0) continue;

                // Fechas ocupadas en aulaAlt o en la cohorte con franja horaria (Fase 2463)
                var ocupadasAlt = new HashSet<string>();
                for (int i = 0; i < actual.Genes.Count; i++)
                {
                    var g = actual.Genes[i];
                    if (g.EsVacante != 0 || g.IdAsignatura == victima.Id) continue;
                    bool enAulaAlt = g.IdAula == aulaAlt.Id;
                    bool mismaCohorte = string.Equals(AgCalendarioConflictos.Cohorte(g), cohorte, StringComparison.Ordinal);
                    if (!enAulaAlt && !mismaCohorte) continue;

                    string franjaG = string.Empty;
                    if (g.IdBloqueHorario > 0 && ctx.Bloques != null)
                    {
                        var b = ctx.Bloques.FirstOrDefault(x => x.Id == g.IdBloqueHorario);
                        franjaG = (b?.Franja ?? string.Empty).Trim().ToUpperInvariant();
                    }

                    foreach (var f in AgInventarioRanuras.FechasDeGen(g))
                    {
                        ocupadasAlt.Add(f.Date.ToString("yyyyMMdd") + "|" + franjaG);
                        if (string.IsNullOrEmpty(franjaG))
                        {
                            ocupadasAlt.Add(f.Date.ToString("yyyyMMdd") + "|");
                        }
                    }
                }

                // FASE 2463: Ranuras libres en aulaAlt respetando franja horaria (SlotCarril)
                var libresAlt = new List<AgPlanificadorCarril.SlotCarril>();
                var ranurasAulaAlt = AgRanuras.PorVentana(aulaAlt.DiasVentana, ctx.Bloques, aulaAlt.Jornada, 4.0);
                foreach (var f in fechasValidasAlt.OrderBy(d => d))
                {
                    int diaIso = AgInventarioRanuras.Iso(f);
                    var ranurasDia = ranurasAulaAlt?.Where(rn => rn.Dia == diaIso).ToList();
                    if (ranurasDia != null && ranurasDia.Count > 0)
                    {
                        foreach (var slot in ranurasDia)
                        {
                            string franjaR = (slot.Franja ?? string.Empty).Trim().ToUpperInvariant();
                            string clave = f.Date.ToString("yyyyMMdd") + "|" + franjaR;
                            string claveGenerica = f.Date.ToString("yyyyMMdd") + "|";
                            if (ocupadasAlt.Contains(clave) || ocupadasAlt.Contains(claveGenerica)) continue;
                            libresAlt.Add(new AgPlanificadorCarril.SlotCarril { Fecha = f, Franja = slot.Franja });
                        }
                    }
                    else
                    {
                        string claveGenerica = f.Date.ToString("yyyyMMdd") + "|";
                        if (!ocupadasAlt.Contains(claveGenerica))
                        {
                            libresAlt.Add(new AgPlanificadorCarril.SlotCarril { Fecha = f, Franja = null });
                        }
                    }
                }

                var clon = actual.Clonar();
                var usadas = new HashSet<string>();
                bool exito = true;

                foreach (var g in genesV.OrderBy(x => x.DiaSemana))
                {
                    int idx = actual.Genes.IndexOf(g);
                    if (idx < 0 || idx >= clon.Genes.Count) { exito = false; break; }

                    var gClon = clon.Genes[idx];
                    int n = (gClon.FechasGen != null && gClon.FechasGen.Count > 0)
                        ? gClon.FechasGen.Count
                        : (int)Math.Max(1, Math.Round(gClon.HorasGen / 4.0));

                    string franjaPreferida = null;
                    if (gClon.IdBloqueHorario > 0 && ctx.Bloques != null)
                    {
                        var bOrig = ctx.Bloques.FirstOrDefault(x => x.Id == gClon.IdBloqueHorario);
                        franjaPreferida = bOrig?.Franja;
                    }

                    var slotsElegidos = libresAlt
                        .Where(s => s.Dia == gClon.DiaSemana && !usadas.Contains(s.Clave) &&
                            (string.IsNullOrEmpty(franjaPreferida) || string.IsNullOrEmpty(s.Franja) ||
                             string.Equals(s.Franja, franjaPreferida, StringComparison.OrdinalIgnoreCase)))
                        .Take(n)
                        .ToList();

                    if (slotsElegidos.Count < n) { exito = false; break; }

                    double dur = (gClon.HorasGen > 0) ? gClon.HorasGen / n : 4.0;
                    string franjaFinal = slotsElegidos[0].Franja ?? franjaPreferida;

                    // FASE 2471: No permitir cambio silencioso de franja horaria en la reubicación a aula alternativa
                    if (!string.IsNullOrEmpty(franjaPreferida) &&
                        !string.IsNullOrEmpty(franjaFinal) &&
                        !string.Equals(franjaFinal, franjaPreferida, StringComparison.OrdinalIgnoreCase))
                    {
                        exito = false;
                        break;
                    }

                    if (!ctx.TryGetBloque(gClon.DiaSemana, dur, franjaFinal, out var bloque) || bloque == null)
                    {
                        exito = false;
                        break;
                    }

                    if (!string.IsNullOrEmpty(franjaPreferida) &&
                        !string.IsNullOrEmpty(bloque.Franja) &&
                        !string.Equals(bloque.Franja, franjaPreferida, StringComparison.OrdinalIgnoreCase))
                    {
                        exito = false;
                        break;
                    }

                    foreach (var s in slotsElegidos) usadas.Add(s.Clave);

                    var fechas = slotsElegidos.Select(s => s.Fecha).OrderBy(d => d).ToList();
                    gClon.IdAula = aulaAlt.Id;
                    gClon.DiasPatron = patronReal;
                    gClon.IdBloqueHorario = bloque.Id;
                    // Actualización integral de clave de grupo con sufijo efectivo y reseteo de patrón (Fase 2385, Fase 2387)
                    var partes = (gClon.ClaveGrupo ?? string.Empty).Split('|');
                    string grupoClave = partes.Length >= 3 && !string.IsNullOrWhiteSpace(partes[2])
                        ? partes[2]
                        : (string.IsNullOrWhiteSpace(gClon.Grupo) ? "A" : gClon.Grupo);
                    gClon.ClaveGrupo = $"{gClon.IdAsignatura}|{aulaAlt.Id}|{grupoClave}";
                    gClon.PatronSemanal = string.Empty;
                    // Fase 2405: Conservar orden de día al mover a aula alterna mediante DiasPatron
                    var diasPatron = (gClon.DiasPatron ?? string.Empty)
                        .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(s => int.TryParse(s.Trim(), out int d) ? d : 0)
                        .Where(d => d >= 1 && d <= 7)
                        .Distinct()
                        .OrderBy(d => d)
                        .ToList();
                    gClon.IndiceDiaPatron = Math.Max(0, diasPatron.IndexOf(gClon.DiaSemana));
                    gClon.FechasGen = fechas;
                    gClon.FechaInicioEstimada = fechas.Min();
                    gClon.FechaFinEstimada = fechas.Max();
                }

                if (exito)
                {
                    res.Add(clon);
                }
            }

            return res;
        }

        private static List<AgIndividuo> GenerarCandidatos(AgIndividuo actual, AgContexto ctx, ParR6 par)
        {
            var res = new List<AgIndividuo>();
            var victima = par.Victima;
            var otro = par.Otro;
            if (victima == null || otro == null || victima.EsFijo) return res;

            var genesV = actual.Genes
                .Where(g => g.EsVacante == 0 && g.IdAsignatura == victima.Id
                         && string.Equals(AgCalendarioConflictos.Cohorte(g), par.Cohorte, StringComparison.Ordinal)
                         && string.Equals(AgCarriles.ClaveCarril(g), par.Carril, StringComparison.Ordinal))
                .ToList();
            if (genesV.Count == 0) return res;

            var inv = AgInventarioRanuras.Construir(actual, ctx, par.Cohorte);
            var carril = inv?.Carriles?.FirstOrDefault(c => string.Equals(c.Clave, par.Carril, StringComparison.Ordinal));
            if (carril == null || carril.FechasValidas == null || carril.FechasValidas.Count == 0) return res;

            var idxV = new HashSet<int>();
            foreach (var g in genesV)
            {
                int idx = actual.Genes.IndexOf(g);
                if (idx >= 0) idxV.Add(idx);
            }

            int idAulaV = genesV[0].IdAula;
            var ocupadasFuera = new HashSet<DateTime>();
            for (int i = 0; i < actual.Genes.Count; i++)
            {
                if (idxV.Contains(i)) continue;
                var g = actual.Genes[i];
                if (g.EsVacante != 0) continue;
                bool mismaAula = g.IdAula == idAulaV;
                bool mismaCohorte = string.Equals(AgCalendarioConflictos.Cohorte(g), par.Cohorte, StringComparison.Ordinal);
                if (!mismaAula && !mismaCohorte) continue;

                foreach (var f in AgInventarioRanuras.FechasDeGen(g)) ocupadasFuera.Add(f.Date);
            }

            var libres = carril.FechasValidas.Where(f => !ocupadasFuera.Contains(f.Date)).ToList();
            if (libres.Count == 0) return res;

            DateTime inicioMin = otro.Fin.Date.AddDays(1);
            for (int i = 0; i < actual.Genes.Count; i++)
            {
                if (idxV.Contains(i)) continue;
                var g = actual.Genes[i];
                if (g.EsVacante != 0) continue;
                if (!string.Equals(AgCarriles.ClaveCarril(g), par.Carril, StringComparison.Ordinal)) continue;
                if (!g.FechaFinEstimada.HasValue) continue;
                var fin = g.FechaFinEstimada.Value.Date.AddDays(1);
                if (fin > inicioMin) inicioMin = fin;
            }

            int diaV = genesV.Select(g => (g.DiaSemana >= 1 && g.DiaSemana <= 7) ? g.DiaSemana : 1).Min();
            var inicios = libres
                .Where(f => AgInventarioRanuras.Iso(f) == diaV && f >= inicioMin)
                .OrderBy(f => f)
                .Take(6)
                .ToList();

            foreach (var inicio in inicios)
            {
                var clon = actual.Clonar();
                var usadas = new HashSet<DateTime>();
                DateTime cursor = inicio;
                bool exito = true;

                foreach (var g in genesV.OrderBy(x => x.DiaSemana))
                {
                    int idx = actual.Genes.IndexOf(g);
                    if (idx < 0 || idx >= clon.Genes.Count)
                    {
                        exito = false;
                        break;
                    }

                    var gClon = clon.Genes[idx];
                    int n = (gClon.FechasGen != null && gClon.FechasGen.Count > 0)
                        ? gClon.FechasGen.Count
                        : (int)Math.Max(1, Math.Round(gClon.HorasGen / 4.0));

                    var fechas = libres
                        .Where(f => f >= cursor && AgInventarioRanuras.Iso(f) == gClon.DiaSemana && !usadas.Contains(f))
                        .Take(n)
                        .ToList();
                    if (fechas.Count < n)
                    {
                        exito = false;
                        break;
                    }

                    foreach (var f in fechas) usadas.Add(f);
                    gClon.FechasGen = fechas;
                    gClon.FechaInicioEstimada = fechas.Min();
                    gClon.FechaFinEstimada = fechas.Max();
                    cursor = fechas[fechas.Count - 1].AddDays(1);
                }

                if (exito) res.Add(clon);
            }

            return res;
        }

        private static string ConstruirEstado(AgIndividuo ind)
        {
            if (ind?.Genes == null) return string.Empty;
            var sb = new System.Text.StringBuilder(ind.Genes.Count * 20);
            for (int i = 0; i < ind.Genes.Count; i++)
            {
                var g = ind.Genes[i];
                sb.Append(i).Append(':')
                  .Append(g.FechaInicioEstimada.HasValue ? g.FechaInicioEstimada.Value.ToString("yyyyMMdd") : "-").Append(':')
                  .Append(g.FechaFinEstimada.HasValue ? g.FechaFinEstimada.Value.ToString("yyyyMMdd") : "-").Append(';');
            }
            return sb.ToString();
        }
    }
}
