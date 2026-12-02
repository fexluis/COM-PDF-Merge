using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Core.Helpers;
using CSharpFunctionalExtensions;

namespace ConversorPDF.XLL.Academic.Application.Services.Genetica
{
    /// <summary>
    /// Fábrica para la generación y mutación constructiva de individuos cromosómicos iniciales.
    /// </summary>
    public class AgFabricaIndividuos
    {
        private readonly Random _random;
        private readonly AgPlanificadorPatronSemanal _planificadorPatron;
        private readonly AgPlanificadorOleadas _planificadorOleadas;
        private readonly Dictionary<int, int> _rotacionDocente = new Dictionary<int, int>(); // Fase 533: reparto balanceado
        // Fase 1090 & Fase 1102: Memoización de planes de oleadas por corrida, aula y parámetros
        private readonly Dictionary<string, Result<AgPlanOleadasResultado>> _cachePlanes =
            new Dictionary<string, Result<AgPlanOleadasResultado>>(StringComparer.Ordinal);
        private long _ultimaCorrida = -1;

        public AgFabricaIndividuos()
            : this(null, null, null)
        {
        }

        public AgFabricaIndividuos(Random random)
            : this(random, null, null)
        {
        }

        public AgFabricaIndividuos(Random random, AgPlanificadorPatronSemanal planificadorPatron)
            : this(random, planificadorPatron, null)
        {
        }

        public AgFabricaIndividuos(int seed)
            : this(new Random(seed), null, null)
        {
        }

        public AgFabricaIndividuos(int seed, AgPlanificadorPatronSemanal planificadorPatron)
            : this(new Random(seed), planificadorPatron, null)
        {
        }

        internal AgFabricaIndividuos(Random random, AgPlanificadorPatronSemanal planificadorPatron, AgPlanificadorOleadas planificadorOleadas)
        {
            _random = random ?? new Random();
            _planificadorPatron = planificadorPatron ?? new AgPlanificadorPatronSemanal();
            _planificadorOleadas = planificadorOleadas ?? new AgPlanificadorOleadas(_planificadorPatron);
        }

        public AgIndividuo CrearAleatorio(AgContexto contexto, long idCorrida, int generacion = 0, AgDiagnosticoTraza traza = null)
        {
            if (contexto == null) throw new ArgumentNullException(nameof(contexto));

            // Fase 1102: Reiniciar caché de planes si cambia la corrida para evitar contaminación entre ejecuciones
            if (_ultimaCorrida != idCorrida)
            {
                _cachePlanes.Clear();
                _ultimaCorrida = idCorrida;
            }

            // AG-RANURAS-TMP: detalle de genes solo en la primera semilla de esta corrida.
            bool diagnosticoPrimeraSemilla = LoggerHelper.ModoVerboso && _cachePlanes.Count == 0;
            _rotacionDocente.Clear(); // Fase 533: reiniciar rotación por individuo
            var trazaEfectiva = traza ?? contexto.Traza;
            int descartadasSemestre = 0;

            var individuo = new AgIndividuo
            {
                IdCorrida = idCorrida,
                Generacion = generacion,
                Estado = AgEstadoIndividuo.NoEvaluado,
                Subunidad = contexto.Subunidad
            };

            var aulasValidas = contexto.Aulas.Where(a => contexto.PuedeGenerarAula(a.Id)).ToList();
            var bloquesValidos = contexto.Bloques.Where(b => b.Activo == 1).ToList();

            int fallbackAulaId = contexto.IdAulaCorrida > 0
                ? contexto.IdAulaCorrida
                : (aulasValidas.Count > 0 ? aulasValidas[0].Id : 0);

            // Fase 475: Derivar grupo del AulaRef cuando ag_aula.grupo sea nulo
            string GrupoDeAula(AgAula a)
            {
                if (a == null) return "A";
                if (!string.IsNullOrWhiteSpace(a.Grupo)) return a.Grupo;
                var partes = (a.AulaRef ?? string.Empty).Split('|');
                return partes.Length >= 5 && partes[4].Length > 0 ? partes[4] : "A";
            }

            // Fase 478: Derivar semestre del AulaRef cuando ag_aula.semestre sea nulo
            string SemestreDeAula(AgAula a)
            {
                if (a == null) return string.Empty;
                if (!string.IsNullOrWhiteSpace(a.Semestre)) return a.Semestre;
                var partes = (a.AulaRef ?? string.Empty).Split('|');
                return partes.Length >= 4 ? partes[3] : string.Empty;
            }

            // Derivar programa del AulaRef cuando ag_aula.idprograma sea nulo/cero
            int ProgramaDeAula(AgAula a)
            {
                if (a == null) return contexto.IdPrograma;
                if (a.IdPrograma > 0) return a.IdPrograma;
                var partes = (a.AulaRef ?? string.Empty).Split('|');
                if (partes.Length >= 3 && int.TryParse(partes[2], out int idProg) && idProg > 0)
                {
                    return idProg;
                }
                return contexto.IdPrograma;
            }

            // Fase 454, Fase 475 & Fase 478: Agrupar por cohorte representativa considerando AulaRef / Semestre + Grupo + Programa
            // Fase 952 / Fase 953: Preservar carriles concurrentes usando AgClaveCohorte y tupla (Cohorte, Jornada, DiasVentana)
            // Fase 1003: Deduplicar por Id de aula para conservar carriles concurrentes de la misma cohorte
            // Fase 1033: DesdeAula evita colisión de registro de Excel-DNA 1.8.0
            var gruposAula = contexto.ManifiestoCobertura != null
                ? aulasValidas.GroupBy(a => a.Id).Select(g => g.FirstOrDefault()).Where(a => a != null).ToList()
                : contexto.IdAulaCorrida > 0
                ? aulasValidas.Where(a => a.Id == contexto.IdAulaCorrida).ToList()
                : (aulasValidas.Count > 0
                    // Fase 1003: deduplicar por Id de aula conserva carriles concurrentes de la misma cohorte
                    ? aulasValidas.GroupBy(a => a.Id).Select(g => g.FirstOrDefault()).Where(a => a != null).ToList()
                    : new List<AgAula> { null });

            foreach (var aula in gruposAula)
            {
                // Fase 2768: Si el aula del alcance no tiene asignaturas elegibles (p. ej. todas excluidas por catálogo),
                // emitir cero genes en lugar de expandir el semestre completo en silencio.
                if (aula != null && contexto.AulasSinAsignaturasElegibles.Contains(aula.Id))
                {
                    LoggerHelper.WarningLimitado($"AulaSinElegibles|{contexto.IdCorrida}|{aula.Id}",
                        $"[Fabrica] Aula {aula.Id} ({aula.AulaRef}) sin asignaturas elegibles: cero genes (excluidas por catálogo).");
                    continue;
                }

                string semAulaRom = AgFormatoAsignatura.SemestreRomano(SemestreDeAula(aula));
                int idProgAula = ProgramaDeAula(aula);

                // Restringir a las asignaturas específicas asignadas a este aula en ag_aula_asignatura (si existen)
                HashSet<int> asigsValidasAula = null;
                if (aula != null && contexto.AulaAsignaturas != null && contexto.AulaAsignaturas.Count > 0)
                {
                    var ids = contexto.AulaAsignaturas.Where(x => x.IdAula == aula.Id && x.IdAsignatura > 0)
                                                      .Select(x => x.IdAsignatura)
                                                      .ToList();
                    if (ids.Count > 0)
                    {
                        asigsValidasAula = new HashSet<int>(ids);
                    }
                }

                // Ronda 206 / Fase 1057: Pre-filtrar y ordenar canónicamente por (OrdenCurricular, Id)
                var asigsCandidatas = new List<Asignatura>();
                foreach (var asig in contexto.Asignaturas)
                {
                    // 1. Filtrar por asignación explícita del aula si ag_aula_asignatura contiene registros para esta aula
                    if ((contexto.ManifiestoCobertura != null && (aula == null || !contexto.ManifiestoCobertura.Relaciones.Any(r => r.Clave.IdAula == aula.Id && r.Clave.IdAsignatura == asig.Id)))
                        || (asigsValidasAula != null && !asigsValidasAula.Contains(asig.Id)))
                    {
                        continue;
                    }

                    // 2. Filtrar por programa: una asignatura no puede programarse en un aula de otro programa (ej. APT-52 vs APT-53)
                    int idProgAsig = asig.IdPrograma;
                    if (idProgAula > 0 && idProgAsig > 0 && idProgAula != idProgAsig)
                    {
                        continue;
                    }

                    // 3. Fase 478 & Fase 481: Cruzar asignatura con aula por semestre (ignorar asignaturas de otros semestres para esta cohorte/aula)
                    if (!string.IsNullOrWhiteSpace(semAulaRom) && semAulaRom != "SIN ASIGNAR")
                    {
                        if (!string.IsNullOrWhiteSpace(asig.Semestre))
                        {
                            string semAsigRom = AgFormatoAsignatura.SemestreRomano(asig.Semestre);
                            if (semAsigRom != "SIN ASIGNAR" && !string.Equals(semAulaRom, semAsigRom, StringComparison.OrdinalIgnoreCase))
                            {
                                descartadasSemestre++;
                                continue;
                            }
                        }
                    }

                    asigsCandidatas.Add(asig);
                }

                int ObtenerOrdenCurricular(int idAsignatura)
                {
                    if (aula != null && contexto.AulaAsignaturaPorAulaAsig != null &&
                        contexto.AulaAsignaturaPorAulaAsig.TryGetValue((aula.Id, idAsignatura), out var aaExacta))
                    {
                        return aaExacta.OrdenCurricular;
                    }
                    if (contexto.AulaAsignaturasPorId != null &&
                        contexto.AulaAsignaturasPorId.TryGetValue(idAsignatura, out var aaDef))
                    {
                        return aaDef.OrdenCurricular;
                    }
                    return 0;
                }

                double ObtenerHorasObjetivo(Asignatura a)
                {
                    AgAulaAsignatura aaObj = (aula != null && contexto.AulaAsignaturaPorAulaAsig != null)
                        ? (contexto.AulaAsignaturaPorAulaAsig.TryGetValue((aula.Id, a.Id), out var exact) ? exact : null)
                        : (contexto.AulaAsignaturasPorId != null && contexto.AulaAsignaturasPorId.TryGetValue(a.Id, out var def) ? def : null);

                    return AgEvaluadorDemandaVentana.HorasObjetivo(a, aaObj);
                }

                var asigsOrdenadas = asigsCandidatas
                    .OrderBy(a => ObtenerOrdenCurricular(a.Id))
                    .ThenBy(a => a.Id)
                    .ToList();

                DateTime fInicioVentana = contexto.Ventana != null ? contexto.Ventana.FechaInicio : DateTime.UtcNow.Date;
                DateTime fFinVentana = contexto.Ventana != null ? contexto.Ventana.FechaFin : DateTime.UtcNow.Date.AddMonths(4);
                var progAulaNivel = aula != null ? contexto.Programas?.FirstOrDefault(p => p.Id == aula.IdPrograma) : null;
                var nivelAulaNivel = AgNivelAcademicoCatalogo.Desde(progAulaNivel?.Modalidad);
                double unidadSesionAula = AgUnidadesSemanales.HorasSesionAula(aula, nivelAulaNivel);

                var itemsPlan = asigsOrdenadas
                    .Select(a => (IdAsignatura: a.Id, Horas: ObtenerHorasObjetivo(a), OrdenCurricular: ObtenerOrdenCurricular(a.Id)))
                    .ToList();

                Dictionary<int, AgPlanOleada> mapaPlanes = null;
                bool planInfactible = false;
                var asigsInfactibles = new HashSet<int>();

                string ObtenerDiasPatron(int idAsig)
                {
                    AgAulaAsignatura aaPatron = (aula != null && contexto.AulaAsignaturaPorAulaAsig != null && contexto.AulaAsignaturaPorAulaAsig.Count > 0)
                        ? (contexto.AulaAsignaturaPorAulaAsig.TryGetValue((aula.Id, idAsig), out var exact) ? exact : null)
                        : (contexto.AulaAsignaturasPorId != null && contexto.AulaAsignaturasPorId.Count > 0 && contexto.AulaAsignaturasPorId.TryGetValue(idAsig, out var def)
                            ? def
                            : contexto.AulaAsignaturas?.FirstOrDefault(x => (aula == null || x.IdAula == aula.Id) && x.IdAsignatura == idAsig));
                    if (aaPatron != null && string.Equals(aaPatron.OrigenPatron, "AUTOMATICO", StringComparison.OrdinalIgnoreCase))
                    {
                        return string.Empty;
                    }
                    return aaPatron?.DiasPatron ?? string.Empty;
                }

                if (aula != null && !string.IsNullOrWhiteSpace(aula.DiasVentana) && itemsPlan.Count > 0)
                {
                    // Fase 1090, 1102, Fase 1170 & Fase 1241: Memoización de plan por corrida, periodo, aula, parámetros y huella de patrones
                    string huellaPatrones = string.Join(";", asigsOrdenadas
                        .Select(a => $"{a.Id}={ObtenerDiasPatron(a.Id)}")
                        .Where(s => !s.EndsWith("=")));

                    string clavePlan = $"{idCorrida}|{contexto.Ventana?.IdPeriodo}|{aula.Id}|{aula.DiasVentana}|{aula.Jornada}|" +
                                       $"{contexto.Bloques?.Count ?? 0}|" +
                                       $"{fInicioVentana:yyyyMMdd}|{fFinVentana:yyyyMMdd}|{unidadSesionAula}|{itemsPlan.Count}|" +
                                       $"{huellaPatrones}|{AgHuellaPlanVentana.Calcular(contexto, aula)}";
                    if (!_cachePlanes.TryGetValue(clavePlan, out var planRes))
                    {
                        if (LoggerHelper.ModoVerboso)
                        {
                            LoggerHelper.Debug($"[AG-RANURAS-TMP] FABRICA_CACHE_MISS corrida={idCorrida} aula={aula.Id} ref={aula.AulaRef} dias={aula.DiasVentana} jornada={aula.Jornada} plazo={fInicioVentana:yyyy-MM-dd}..{fFinVentana:yyyy-MM-dd} " +
                                "demanda=" + string.Join(";", itemsPlan.Select(p => $"{p.IdAsignatura}:{p.Horas}h:orden={p.OrdenCurricular}")) + " patrones=" + huellaPatrones);
                        }
                        // Fase 2615 / Fase 2621: Normalización pre-plan canónica compartida con AgValidadorVentana
                        var patronesPlan = PrepararPatronesPlan(
                            aula,
                            itemsPlan.Select(it => (it.IdAsignatura, ObtenerDiasPatron(it.IdAsignatura))),
                            contexto);

                        planRes = _planificadorOleadas.Construir(
                            itemsPlan,
                            aula.DiasVentana,
                            fInicioVentana,
                            fFinVentana,
                            unidadSesionAula,
                            contexto.EsFestivo,
                            contexto.Bloques,      // Fase 1170
                            aula.Jornada,          // Fase 1170
                            patronesPlan, $"corrida={idCorrida} aula={aula.Id} ref={aula.AulaRef} origen=fabrica");
                        _cachePlanes[clavePlan] = planRes;
                    }

                    if (planRes.IsSuccess)
                    {
                        // Fase 1092: Preservar planes de las asignaturas factibles
                        mapaPlanes = planRes.Value.Planes.ToDictionary(p => p.IdAsignatura);
                        if (planRes.Value.Infactibles.Count > 0)
                        {
                            foreach (var idInf in planRes.Value.Infactibles)
                            {
                                asigsInfactibles.Add(idInf);
                            }
                            LoggerHelper.WarningLimitado(
                                $"PlanOleadasParcial|{contexto?.IdCorrida}|{aula.Id}",
                                $"[AgFabricaIndividuos] Aula {aula.Id} ({aula.AulaRef}): {planRes.Value.Infactibles.Count} asignaturas infactibles aisladas ({string.Join(",", planRes.Value.Infactibles)}); {mapaPlanes.Count} factibles conservadas.");
                        }
                    }
                    else
                    {
                        planInfactible = true;
                        LoggerHelper.WarningLimitado(
                            $"PlanOleadasFallo|{contexto?.IdCorrida}|{aula.Id}",
                            $"[AgFabricaIndividuos] Plan oleadas infactible para aula {aula.Id} ({aula.AulaRef}): {planRes.Error}");
                    }
                }
                else if (aula != null && string.IsNullOrWhiteSpace(aula.DiasVentana) && itemsPlan.Count > 0)
                {
                    // Fase 1093: Si el aula carece de DiasVentana, marcar cohorte como infactible en vez de planificar con default {2,3}
                    planInfactible = true;
                    LoggerHelper.WarningLimitado(
                        $"AulaSinVentana|{contexto?.IdCorrida}|{aula.Id}",
                        $"[AgFabricaIndividuos] Aula {aula.Id} ({aula.AulaRef}): sin DiasVentana declarados; cohorte en cuarentena SIN_PLAN_OLEADA (I1).");
                }

                int idxAsig = 0;
                // Fase 2623 / Fase 2634 / Fase 2653: Agenda de ocupación por intervalo real (Fecha, Inicio, Fin, Franja)
                // sembrada con las sesiones conservadas del aula para impedir que la ruta fallback asigne fechas ya ocupadas
                var agendaOcupacionAula = new HashSet<(DateTime Fecha, TimeSpan Inicio, TimeSpan Fin, string Franja)>();
                if (aula != null && contexto.SesionesConservadas != null)
                {
                    foreach (var fija in contexto.SesionesConservadas
                        .Where(s => s != null && s.Clave != null && s.Clave.IdAula == aula.Id && s.Inicio < s.Fin))
                    {
                        agendaOcupacionAula.Add((fija.Fecha.Date, fija.Inicio, fija.Fin, string.Empty));
                    }
                }
                foreach (var asig in asigsOrdenadas)
                {
                    // Seleccionar docente del pool habilitado (Fase 295 / Fase 462)
                    int idDocente = 0;
                    if (contexto.PoolPorAsignatura != null && contexto.PoolPorAsignatura.TryGetValue(asig.Id, out var poolAsig) && poolAsig.Count > 0)
                    {
                        var habilitados = poolAsig.Where(p => p.Activo == 1 && (contexto.IdTerceroVacante <= 0 || p.IdTercero != contexto.IdTerceroVacante)).ToList();
                        if (habilitados.Count > 0)
                        {
                            var orden = habilitados
                                .OrderBy(p => p.VecesAsignada)
                                .ThenBy(p => p.IdTercero)
                                .ToList();
                            if (!_rotacionDocente.TryGetValue(asig.Id, out int rot))
                                rot = _random.Next(orden.Count);
                            var elegido = orden[rot % orden.Count];
                            _rotacionDocente[asig.Id] = rot + 1;
                            idDocente = elegido.IdTercero;
                        }
                    }

                    int esVacante = idDocente > 0 ? 0 : 1;
                    string motivoVacante = string.Empty;
                    int candidatosPool = (contexto.PoolPorAsignatura != null && contexto.PoolPorAsignatura.TryGetValue(asig.Id, out var plCount))
                        ? plCount.Count(p => p.Activo == 1 && (contexto.IdTerceroVacante <= 0 || p.IdTercero != contexto.IdTerceroVacante))
                        : 0;

                    if (esVacante == 1)
                    {
                        idDocente = contexto.IdTerceroVacante;
                        // Fase 2058: Clasificar con el semestre y programa de la cohorte/aula real
                        var motivo = ClasificarMotivo(contexto, asig, aula?.Semestre ?? asig.Semestre, asig.IdPrograma > 0 ? asig.IdPrograma : (aula?.IdPrograma ?? 0));
                        motivoVacante = motivo.Codigo();
                        candidatosPool = 0;
                    }

                    // Fase 1077, Fase 1085 & Fase 1099: aislar vacante por asignatura sin plan factible usando SIN_PLAN_OLEADA (I5)
                    bool cohorteSinPlan = planInfactible && asigsInfactibles.Count == 0;
                    bool esAsigSinPlan = asigsInfactibles.Contains(asig.Id) || cohorteSinPlan;
                    if (esAsigSinPlan)
                    {
                        esVacante = 1;
                        motivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                        if (contexto.IdTerceroVacante > 0)
                        {
                            idDocente = contexto.IdTerceroVacante;
                        }
                    }

                    int idAula = aula != null
                        ? aula.Id
                        : (contexto.IdAulaCorrida > 0 ? contexto.IdAulaCorrida : fallbackAulaId);

                    int idSede = (aula != null && aula.IdSede > 0) ? aula.IdSede : asig.IdSede;
                    if (idSede <= 0)
                    {
                        if (contexto.AulasPorId != null && contexto.AulasPorId.TryGetValue(idAula, out var aSede) && aSede.IdSede > 0)
                        {
                            idSede = aSede.IdSede;
                        }
                        else if (contexto.IdSede > 0)
                        {
                            idSede = contexto.IdSede;
                        }
                    }

                    AgBloqueHorario bloque = bloquesValidos.Count > 0 ? bloquesValidos[_random.Next(bloquesValidos.Count)] : (contexto.Bloques.Count > 0 ? contexto.Bloques[0] : null);

                    DateTime fechaInicio = fInicioVentana;
                    DateTime fechaFin = fFinVentana;

                    AgAulaAsignatura aa = (aula != null && contexto.AulaAsignaturaPorAulaAsig != null && contexto.AulaAsignaturaPorAulaAsig.Count > 0)
                        ? (contexto.AulaAsignaturaPorAulaAsig.TryGetValue((aula.Id, asig.Id), out var aaExacta) ? aaExacta : null)
                        : (contexto.AulaAsignaturasPorId != null && contexto.AulaAsignaturasPorId.Count > 0 && contexto.AulaAsignaturasPorId.TryGetValue(asig.Id, out var aaDef)
                            ? aaDef
                            : contexto.AulaAsignaturas?.FirstOrDefault(x => (aula == null || x.IdAula == aula.Id) && x.IdAsignatura == asig.Id));

                    double totalHoras = ObtenerHorasObjetivo(asig);

                    string grupoEfectivo = (aula != null)
                        ? GrupoDeAula(aula)
                        : (!string.IsNullOrWhiteSpace(contexto.GrupoActual) ? contexto.GrupoActual : "A");
                    string claveGrupo = $"{asig.Id}|{idAula}|{grupoEfectivo}";

                    var progAula = aula != null ? contexto.Programas?.FirstOrDefault(p => p.Id == aula.IdPrograma) : null;
                    var nivelAula = AgNivelAcademicoCatalogo.Desde(progAula?.Modalidad);
                    int horasEfectivas = (int)AgUnidadesSemanales.HorasSesionAula(aula, nivelAula);

                    List<int> diasK;
                    IReadOnlyList<AgRanura> ranurasPatron = null;
                    IReadOnlyList<AgSesionPlanificada> sesionesPlanificadas = null;
                    bool planSingletonInvalido = false;
                    if (mapaPlanes != null && mapaPlanes.TryGetValue(asig.Id, out var planOleada))
                    {
                        fechaInicio = planOleada.FechaInicio;
                        fechaFin = planOleada.FechaFin;
                        diasK = planOleada.DiasPatron.ToList();
                        bool planTieneFechas = planOleada.Sesiones != null && planOleada.Sesiones.Count > 0;
                        bool planTieneDosDias = !AgPatronDiasMinimos.EsInsuficiente(diasK);

                        if (planTieneFechas)
                        {
                            // Fase 2616 / Fase 2622: Conservar secuencia fechada del planificador filtrando RanurasPatron
                            // exclusivamente a ranuras que realmente tienen sesiones (evita genes fantasma con FechasGen=0 / HorasGen=0).
                            var ranurasConSesiones = (planOleada.RanurasPatron ?? new List<AgRanura>())
                                .Where(r => planOleada.Sesiones.Any(s => s.Ranura.Equals(r)))
                                .ToList();

                            ranurasPatron = ranurasConSesiones.Count > 0
                                ? ranurasConSesiones
                                : planOleada.Sesiones.Select(s => s.Ranura).Distinct().ToList();

                            // Fase 2642 / Fase 2643 / Fase 2644: Validar dominio ISO [1..7], pertenencia a la ventana del aula
                            // e igualdad exacta de conjuntos entre diasK y ranuras fechadas reales (única excepción: sábado 6M+6T).
                            var ventanaAulaPlan = aula != null && !string.IsNullOrWhiteSpace(aula.DiasVentana)
                                ? AgCarriles.Ventana(aula.DiasVentana)
                                : null;

                            bool diasKOrigenValido = diasK.Count > 0
                                && diasK.All(d => d >= 1 && d <= 7)
                                && (ventanaAulaPlan == null || ventanaAulaPlan.Count == 0 || diasK.All(ventanaAulaPlan.Contains));

                            // Si el plan proviene de una banda válida más amplia (ej. 8h = 2 sesiones en banda de 3 días {1,2,5}),
                            // alinear diasK a los días reales con sesiones solo cuando esos días ya cumplen >=2 días distintos
                            // y pertenecen a diasK; nunca estrechar un patrón a 1 solo día (como {6,7} -> {6}).
                            if (diasKOrigenValido && ranurasPatron.Count >= AgPatronDiasMinimos.MinimoDias)
                            {
                                var diasRealesConSesiones = ranurasPatron
                                    .Select(r => r.Dia)
                                    .Distinct()
                                    .OrderBy(d => d)
                                    .ToList();
                                if (diasRealesConSesiones.Count >= AgPatronDiasMinimos.MinimoDias
                                    && diasRealesConSesiones.Count < diasK.Distinct().Count()
                                    && diasRealesConSesiones.All(diasK.Contains))
                                {
                                    diasK = diasRealesConSesiones;
                                }
                            }

                            if (!diasKOrigenValido || !CumpleDiasMinimosReales(diasK, ranurasPatron, ventanaAulaPlan))
                            {
                                planSingletonInvalido = true;
                                asigsInfactibles.Add(asig.Id);
                                esVacante = 1;
                                motivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                                if (contexto.IdTerceroVacante > 0)
                                {
                                    idDocente = contexto.IdTerceroVacante;
                                }
                                LoggerHelper.WarningLimitado(
                                    $"PlanSingletonInvalido|{contexto?.IdCorrida}|{idAula}|{asig.Id}",
                                    $"[Fabrica] Aula {idAula} asig {asig.Id}: plan fechado incoherente, fuera de ventana o sin 2 días reales (diasK=[{string.Join(",", diasK)}], ranuras=[{string.Join(",", ranurasPatron.Select(r => $"{r.Dia}:{r.Franja}"))}], ventana='{aula?.DiasVentana}'); cuarentena SIN_PLAN_OLEADA.");
                            }

                            sesionesPlanificadas = planOleada.Sesiones;
                        }
                        else
                        {
                            // Fase 2616 / Fase 2623: El resguardo post-plan solo aplica cuando no existen sesiones fechadas
                            if (!planTieneDosDias && aula != null && !string.IsNullOrWhiteSpace(aula.DiasVentana))
                            {
                                var vAula = AgCarriles.Ventana(aula.DiasVentana);
                                if (vAula.Count >= AgPatronDiasMinimos.MinimoDias)
                                {
                                    var normalizados = AgPatronDiasMinimos.Normalizar(diasK, vAula, completar: true);
                                    if (normalizados.Count >= AgPatronDiasMinimos.MinimoDias)
                                    {
                                        diasK = normalizados.ToList();

                                        ranurasPatron = AgRanuras.PorVentana(
                                            aula.DiasVentana, contexto.Bloques, aula.Jornada, horasEfectivas)
                                            .Where(r => normalizados.Contains(r.Dia))
                                            .ToList();
                                    }
                                }
                            }

                            if (ranurasPatron == null || ranurasPatron.Count == 0)
                            {
                                ranurasPatron = planOleada.RanurasPatron;
                            }
                            sesionesPlanificadas = null;
                        }
                    }
                    else
                    {
                        diasK = AgPlanificadorPatronSemanal.DiasKDe(aa, aula, idxAsig).ToList();
                    }

                    // Fase 1157: Resolver ranuras directamente si no vinieron en el plan
                    // Corrida 92 / Revisión: Conservar SIEMPRE sesiones fechadas válidas provenientes del planificador.
                    // Si ya existe un plan fechado con sesiones planificadas para un aula-asignatura real, no debe
                    // descartarse ni limitarse artificialmente a 2 ranuras (preservando huecos recuperados).
                    // Únicamente cuando NO exista un plan fechado válido (o en fixtures sin relación aa) se recurre
                    // al reparto canónico de carriles.
                    bool tienePlanFechadoValido = aa != null && sesionesPlanificadas != null && sesionesPlanificadas.Count > 0;
                    if (tienePlanFechadoValido && (ranurasPatron == null || ranurasPatron.Count == 0))
                    {
                        ranurasPatron = sesionesPlanificadas.Select(s => s.Ranura).Distinct().ToList();
                    }

                    if (!tienePlanFechadoValido)
                    {
                        // Fase 2249 / Fase 2253: El origen AUTOMATICO no se considera patrón declarado para no bloquear resiembra
                        bool tienePatronDeclarado = aa != null
                            && !string.IsNullOrWhiteSpace(aa.DiasPatron)
                            && !string.Equals(aa.OrigenPatron, "AUTOMATICO", StringComparison.OrdinalIgnoreCase);
                        bool esAutomatica = !tienePatronDeclarado && string.IsNullOrWhiteSpace(ObtenerDiasPatron(asig.Id));
                        var diasVentana = aula != null && !string.IsNullOrWhiteSpace(aula.DiasVentana) ? AgCarriles.Ventana(aula.DiasVentana) : null;
                        int cantCarriles = diasVentana != null ? AgCarriles.Cantidad(diasVentana) : 1;

                        if (ranurasPatron == null || ranurasPatron.Count == 0
                            || (esAutomatica && cantCarriles > 1 && (ranurasPatron.Count > AgCarriles.RanurasPorCarril
                                || (diasVentana != null && diasVentana.Count == 5 && ranurasPatron.Select(r => r.Dia).Distinct().Count() == 1))))
                        {
                            ranurasPatron = AgPlanificadorPatronSemanal.RanurasDe(aa, aula, idxAsig, contexto.Bloques, horasEfectivas);
                            // Fase 2647: Al reemplazar ranurasPatron desde RanurasDe, sincronizar diasK con las ranuras recién resueltas
                            diasK = ranurasPatron.Select(r => r.Dia).Distinct().OrderBy(d => d).ToList();
                            sesionesPlanificadas = null;
                        }
                    }

                    // Fase 2632 / Fase 2647: Aplicar la validación conjunta exacta (diasK, ranurasPatron, ventana)
                    // también en la ruta fallback sin sesiones fechadas para impedir incoherencias como 6,7+[6M,6T], 4,9 o días fuera de ventana.
                    var ventanaFallback = aula != null && !string.IsNullOrWhiteSpace(aula.DiasVentana)
                        ? AgCarriles.Ventana(aula.DiasVentana)
                        : null;
                    if (!planSingletonInvalido
                        && ranurasPatron != null
                        && ranurasPatron.Count > 0
                        && !CumpleDiasMinimosReales(diasK, ranurasPatron, ventanaFallback))
                    {
                        planSingletonInvalido = true;
                        asigsInfactibles.Add(asig.Id);
                        esVacante = 1;
                        motivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                        if (contexto.IdTerceroVacante > 0)
                        {
                            idDocente = contexto.IdTerceroVacante;
                        }
                        LoggerHelper.WarningLimitado(
                            $"PlanSingletonFallbackInvalido|{contexto?.IdCorrida}|{idAula}|{asig.Id}",
                            $"[Fabrica] Aula {idAula} asig {asig.Id}: patrón fallback incoherente, fuera de ventana o sin 2 días reales (diasK=[{string.Join(",", diasK)}], ranuras=[{string.Join(",", ranurasPatron.Select(r => $"{r.Dia}:{r.Franja}"))}], ventana='{aula?.DiasVentana}'); cuarentena SIN_PLAN_OLEADA.");
                    }

                    if (ranurasPatron != null && ranurasPatron.Count > 0)
                    {
                        int nRan = ranurasPatron.Count;
                        int totalSesiones = (int)Math.Ceiling(totalHoras / (double)horasEfectivas);
                        int[] sesionesRan = new int[nRan];
                        if (nRan == 1)
                        {
                            sesionesRan[0] = totalSesiones;
                        }
                        else
                        {
                            int s0 = (int)Math.Ceiling(totalSesiones / (double)nRan);
                            sesionesRan[0] = s0;
                            for (int rIdx = 1; rIdx < nRan; rIdx++)
                            {
                                int rem = totalSesiones - sesionesRan.Take(rIdx).Sum();
                                sesionesRan[rIdx] = (int)Math.Ceiling(rem / (double)(nRan - rIdx));
                            }
                        }

                        // Fase 1168 / Fase 2622: Distinct para evitar duplicados ("6,6") y conservar planOleada.DiasPatron cuando hay plan fechado
                        string strDiasPatron = (tienePlanFechadoValido && diasK != null && diasK.Count > 0)
                            ? string.Join(",", diasK.Distinct())
                            : string.Join(",", ranurasPatron.Select(r => r.Dia).Distinct());
                        bool huboGenOmitido = false;
                        for (int i = 0; i < nRan; i++)
                        {
                            var ranura = ranurasPatron[i];
                            int diaIso = ranura.Dia;
                            var permitidasRanura = AgRanuras.FranjasDe(diaIso, aula?.Jornada, ranura.Horas);
                            // Fase 1293, Fase 1309 & Fase 1802: si hay plan fechado con sesiones o es día 6 con 2+ franjas, priorizar franja exacta
                            bool tienePlanFechado = sesionesPlanificadas != null && sesionesPlanificadas.Count > 0;
                            bool franjaExactaPrioritaria = tienePlanFechado || (diaIso == 6 && permitidasRanura.Count > 1);

                            Func<AgBloqueHorario, bool> coincideRanura = b =>
                                b.Activo == 1
                                && b.DiaSemanaNumero == diaIso
                                && Math.Abs(b.DuracionHoras - ranura.Horas) < 0.001
                                && ((permitidasRanura.Count == 0 || franjaExactaPrioritaria)
                                    ? string.Equals(b.Franja, ranura.Franja, StringComparison.OrdinalIgnoreCase)
                                    : permitidasRanura.Any(f => string.Equals(f, b.Franja, StringComparison.OrdinalIgnoreCase)));

                            AgBloqueHorario bloqueRanura = null;
                            if (bloquesValidos != null)
                            {
                                bloqueRanura = bloquesValidos.Where(coincideRanura).OrderBy(b => b.Id).FirstOrDefault();
                            }
                            if (bloqueRanura == null && contexto.Bloques != null)
                            {
                                string subAula = (aula?.Subunidad ?? string.Empty).Trim();
                                bloqueRanura = contexto.Bloques
                                    .Where(coincideRanura)
                                    .OrderByDescending(b => string.Equals((b.Subunidad ?? string.Empty).Trim(), subAula, StringComparison.OrdinalIgnoreCase))
                                    .ThenBy(b => b.Id)
                                    .FirstOrDefault();
                            }

                            // Fase 1300 & Fase 1802: catálogo sin bloque de la franja exacta -> conservar comportamiento legacy y avisar
                            // Corrida 92: impedir fallback de franja cuando existen sesiones planificadas para evitar superposiciones
                            if (bloqueRanura == null && franjaExactaPrioritaria && !tienePlanFechado)
                            {
                                Func<AgBloqueHorario, bool> coincideLegacy = b =>
                                    b.Activo == 1
                                    && b.DiaSemanaNumero == diaIso
                                    && Math.Abs(b.DuracionHoras - ranura.Horas) < 0.001
                                    && (permitidasRanura.Count == 0 || permitidasRanura.Any(f => string.Equals(f, b.Franja, StringComparison.OrdinalIgnoreCase)));

                                bloqueRanura = (bloquesValidos ?? new List<AgBloqueHorario>()).Where(coincideLegacy).OrderBy(b => b.Id).FirstOrDefault()
                                            ?? (contexto.Bloques ?? new List<AgBloqueHorario>()).Where(coincideLegacy).OrderBy(b => b.Id).FirstOrDefault();

                                LoggerHelper.WarningLimitado(
                                    $"FranjaSinBloque|{contexto?.IdCorrida}|{idAula}|{diaIso}|{ranura.Franja}",
                                    bloqueRanura != null
                                        ? $"[Fabrica] Sin bloque {ranura.Horas}h franja '{ranura.Franja}' día {diaIso} (aula {idAula}); se aplica fallback legacy."
                                        : $"[Fabrica] Sin bloque {ranura.Horas}h franja '{ranura.Franja}' día {diaIso} (aula {idAula}); gen quedará en cuarentena (I6).");
                            }

                            var gen = new AgGen
                            {
                                IdAsignatura = asig.Id,
                                IdPrograma = asig.IdPrograma > 0 ? asig.IdPrograma : ((aula != null && aula.IdPrograma > 0) ? aula.IdPrograma : contexto.IdPrograma),
                                IdSede = idSede,
                                Semestre = (aula != null && !string.IsNullOrWhiteSpace(aula.Semestre)) ? aula.Semestre : (asig.Semestre ?? string.Empty),
                                Grupo = grupoEfectivo,
                                IdTercero = idDocente,
                                IdAula = idAula,
                                IndiceDiaPatron = i,
                                PatronSemanal = totalSesiones.ToString(),
                                DiasPatron = strDiasPatron,
                                ClaveGrupo = claveGrupo,
                                TotalHorasAsignatura = totalHoras,
                                FechaInicioEstimada = fechaInicio,
                                FechaFinEstimada = fechaFin,
                                EsFijo = 0,
                                EsVacante = esVacante,
                                MotivoVacante = motivoVacante,
                                CandidatosPool = candidatosPool,
                                Estado = AgEstadoGen.Valido,
                                Subunidad = contexto.Subunidad
                            };

                            if (aula != null) gen.AsignarAula(aula);
                            gen.IdSede = idSede;
                            gen.Grupo = grupoEfectivo;
                            gen.ClaveGrupo = claveGrupo;

                            if (bloqueRanura != null)
                            {
                                gen.AsignarBloque(bloqueRanura);
                                gen.HorasSemanales = bloqueRanura.DuracionHoras > 0 ? bloqueRanura.DuracionHoras : (double)horasEfectivas;
                                gen.EsFijoTemporal = true;
                            }
                            else
                            {
                                // Fase 1071 / Fase 1157: Sin bloque de la ranura -> cuarentena (I6)
                                gen.IdBloqueHorario = 0;
                                gen.DiaSemana = diaIso;
                                gen.HorasSemanales = horasEfectivas;
                                gen.EsVacante = 1;
                                gen.Estado = AgEstadoGen.Incompleto;
                                if (contexto.IdTerceroVacante > 0) gen.IdTercero = contexto.IdTerceroVacante;
                                gen.MotivoVacante = AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo();
                                LoggerHelper.WarningLimitado(
                                    $"BloqueRanuraInexistente|{contexto?.IdCorrida}|{gen.IdAula}|{diaIso}|{ranura.Franja}|{horasEfectivas}",
                                    $"[Fabrica] Aula {gen.IdAula}: sin bloque de {horasEfectivas}h para día {diaIso} franja '{ranura.Franja}'; gen en cuarentena (I6).");
                            }

                            // Fechas específicas precalculadas por ranura (Fase 2622 / Fase 2623)
                            string franjaNorm = (ranura.Franja ?? string.Empty).Trim().ToUpperInvariant();
                            if (sesionesPlanificadas != null && sesionesPlanificadas.Count > 0)
                            {
                                gen.FechasGen = sesionesPlanificadas
                                    .Where(s => s.Ranura.Equals(ranura))
                                    .Select(s => s.Fecha)
                                    .OrderBy(d => d)
                                    .ToList();
                            }
                            else
                            {
                                // Ruta fallback sin sesiones fechadas: respetar agenda de ocupación por intervalo real (Fecha, Inicio, Fin) del aula (Fase 2634)
                                var fechasLibres = new List<DateTime>();
                                if (sesionesRan[i] > 0)
                                {
                                    var cursorFecha = fechaInicio.Date;
                                    while (cursorFecha <= fechaFin.Date && fechasLibres.Count < sesionesRan[i])
                                    {
                                        int diaCursor = cursorFecha.DayOfWeek == DayOfWeek.Sunday ? 7 : (int)cursorFecha.DayOfWeek;
                                        if (diaCursor == diaIso
                                            && !contexto.EsFestivo(cursorFecha)
                                            && !OcupaEnAgenda(agendaOcupacionAula, cursorFecha, bloqueRanura, franjaNorm))
                                        {
                                            fechasLibres.Add(cursorFecha);
                                        }
                                        if (cursorFecha == fechaFin.Date) { break; }
                                        cursorFecha = cursorFecha.AddDays(1);
                                    }
                                }
                                gen.FechasGen = fechasLibres;
                            }
                            gen.HorasGen = gen.FechasGen.Count * horasEfectivas;
                            if (diagnosticoPrimeraSemilla)
                            {
                                LoggerHelper.Debug($"[AG-RANURAS-TMP] FABRICA_FECHAS corrida={idCorrida} aula={gen.IdAula} asig={gen.IdAsignatura} dia={diaIso} franja={ranura.Franja} fuente={(sesionesPlanificadas != null && sesionesPlanificadas.Count > 0 ? "plan_fechado" : "calendario_legacy")} fechas={gen.FechasGen.Count}");
                            }

                            // Fase 2622 / Fase 2627 / Fase 2633 / Fase 2649: Defensa universal anti-fantasma (plan fechado y ruta fallback).
                            // Ningún gen no cuarentenado puede emitirse con FechasGen vacío o HorasGen <= 0;
                            // si ocurre, se limpia FechasGen/HorasGen, se marca huboGenOmitido para cuarentenar y se omite.
                            if (!cohorteSinPlan && !planSingletonInvalido && (gen.FechasGen == null || gen.FechasGen.Count == 0 || gen.HorasGen <= 0))
                            {
                                gen.IdBloqueHorario = 0;
                                gen.DiasPatron = string.Empty;
                                gen.EsVacante = 1;
                                gen.Estado = AgEstadoGen.Incompleto;
                                gen.MotivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                                gen.FechasGen = new List<DateTime>();
                                gen.HorasGen = 0;
                                huboGenOmitido = true;
                                asigsInfactibles.Add(asig.Id);
                                LoggerHelper.WarningLimitado(
                                    $"GenFantasmaOmitido|{contexto?.IdCorrida}|{idAula}|{asig.Id}|{diaIso}|{ranura.Franja}",
                                    $"[Fabrica] Aula {idAula} asig {asig.Id}: ranura D{diaIso}/{ranura.Franja} sin fechas disponibles (fechado={tienePlanFechado}); gen fantasma omitido.");
                                continue;
                            }

                            // Fase 1099 / Fase 2623 / Fase 2649: la cuarentena (cohorte sin plan o plan singleton inválido) anula bloque,
                            // estado, FechasGen y HorasGen (conservando TotalHorasAsignatura para trazabilidad) para impedir materialización indebida.
                            if (cohorteSinPlan || planSingletonInvalido)
                            {
                                gen.IdBloqueHorario = 0;
                                gen.DiasPatron = string.Empty;
                                gen.EsVacante = 1;
                                gen.Estado = AgEstadoGen.Incompleto;
                                gen.FechasGen = new List<DateTime>();
                                gen.HorasGen = 0;
                                if (planSingletonInvalido || aula == null || string.IsNullOrWhiteSpace(aula.DiasVentana) || gen.MotivoVacante != AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo())
                                {
                                    gen.MotivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                                }
                            }
                            else if (gen.FechasGen != null && bloqueRanura != null)
                            {
                                var iniOcup = bloqueRanura.EsHorarioValido ? bloqueRanura.TimeSpanInicio : TimeSpan.Zero;
                                var finOcup = bloqueRanura.EsHorarioValido ? bloqueRanura.TimeSpanFin : TimeSpan.Zero;
                                foreach (var fOcup in gen.FechasGen)
                                {
                                    agendaOcupacionAula.Add((fOcup.Date, iniOcup, finOcup, franjaNorm));
                                }
                            }

                            individuo.Genes.Add(gen);
                        }

                        // Fase 2633 / Fase 2649 / Fase 2657: Si se omitió algún gen fantasma por falta de fechas,
                        // cuarentenar los genes parciales limpiando FechasGen/HorasGen y reconstruir agendaOcupacionAula
                        // desde conservadas + genes válidos restantes del aula para liberar fechas de los genes cuarentenados.
                        if (huboGenOmitido)
                        {
                            foreach (var gParcial in individuo.Genes.Where(g => g.ClaveGrupo == claveGrupo))
                            {
                                gParcial.IdBloqueHorario = 0;
                                gParcial.DiasPatron = string.Empty;
                                gParcial.EsVacante = 1;
                                gParcial.Estado = AgEstadoGen.Incompleto;
                                gParcial.MotivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                                gParcial.FechasGen = new List<DateTime>();
                                gParcial.HorasGen = 0;
                            }

                            agendaOcupacionAula.Clear();
                            if (aula != null && contexto.SesionesConservadas != null)
                            {
                                foreach (var fija in contexto.SesionesConservadas
                                    .Where(s => s != null && s.Clave != null && s.Clave.IdAula == aula.Id && s.Inicio < s.Fin))
                                {
                                    agendaOcupacionAula.Add((fija.Fecha.Date, fija.Inicio, fija.Fin, string.Empty));
                                }
                            }

                            foreach (var gValido in individuo.Genes.Where(g =>
                                g.IdAula == idAula
                                && g.IdBloqueHorario > 0
                                && g.Estado == AgEstadoGen.Valido
                                && g.FechasGen != null
                                && g.FechasGen.Count > 0))
                            {
                                AgBloqueHorario bGen = null;
                                if (contexto.BloquesPorId != null)
                                {
                                    contexto.BloquesPorId.TryGetValue(gValido.IdBloqueHorario, out bGen);
                                }
                                if (bGen == null && contexto.Bloques != null)
                                {
                                    bGen = contexto.Bloques.FirstOrDefault(b => b.Id == gValido.IdBloqueHorario);
                                }
                                if (bGen == null)
                                {
                                    continue;
                                }

                                var iniGen = bGen.EsHorarioValido ? bGen.TimeSpanInicio : TimeSpan.Zero;
                                var finGen = bGen.EsHorarioValido ? bGen.TimeSpanFin : TimeSpan.Zero;
                                string franjaGen = (bGen.Franja ?? string.Empty).Trim().ToUpperInvariant();
                                foreach (var fGen in gValido.FechasGen)
                                {
                                    agendaOcupacionAula.Add((fGen.Date, iniGen, finGen, franjaGen));
                                }
                            }
                        }

                        // Fase 416 / Fase 432 / Fase 2633 / Fase 2638: Verificación constructiva de Invariante I1 (Σ HorasGen == totalHoras).
                        // Solo se ajusta cuando no hubo genes omitidos ni cuarentena (planSingletonInvalido / cohorteSinPlan)
                        // para no inflar HorasGen en genes inválidos ni desacoplar HorasGen de FechasGen.
                        double sumaG = individuo.Genes.Where(g => g.ClaveGrupo == claveGrupo).Sum(g => g.HorasGen);
                        if (!huboGenOmitido
                            && !planSingletonInvalido
                            && !cohorteSinPlan
                            && Math.Abs(sumaG - totalHoras) > 0.001)
                        {
                            LoggerHelper.WarningLimitado(
                                $"InvarianteI1RanurasAjuste|{claveGrupo}",
                                $"[Fabrica] {claveGrupo}: Σ HorasGen={sumaG:0.#} != TotalHoras={totalHoras:0.#}; ajustando...");
                            double delta = totalHoras - sumaG;
                            foreach (var g in individuo.Genes.Where(g => g.ClaveGrupo == claveGrupo).OrderByDescending(g => g.HorasGen))
                            {
                                if (Math.Abs(delta) < 0.0001) break;
                                double nuevo = Math.Max(0.0, g.HorasGen + delta);
                                delta -= nuevo - g.HorasGen;
                                g.HorasGen = nuevo;
                            }
                        }
                    }
                    else if (diasK.Count == 1)
                    {
                        var gen = new AgGen
                        {
                            IdAsignatura = asig.Id,
                            IdPrograma = asig.IdPrograma > 0 ? asig.IdPrograma : ((aula != null && aula.IdPrograma > 0) ? aula.IdPrograma : contexto.IdPrograma),
                            IdSede = idSede,
                            Semestre = (aula != null && !string.IsNullOrWhiteSpace(aula.Semestre)) ? aula.Semestre : (asig.Semestre ?? string.Empty),
                            Grupo = grupoEfectivo,
                            IdTercero = idDocente,
                            IdAula = idAula,
                            TotalHorasAsignatura = totalHoras,
                            HorasGen = totalHoras,
                            ClaveGrupo = claveGrupo,
                            FechaInicioEstimada = fechaInicio,
                            FechaFinEstimada = fechaFin,
                            EsFijo = 0,
                            EsVacante = esVacante,
                            MotivoVacante = motivoVacante,
                            CandidatosPool = candidatosPool,
                            Estado = AgEstadoGen.Valido,
                            Subunidad = contexto.Subunidad
                        };

                        if (aula != null) gen.AsignarAula(aula);
                        gen.IdSede = idSede;
                        gen.Grupo = grupoEfectivo;
                        gen.ClaveGrupo = claveGrupo;

                        int diaIsoSingle = diasK[0];
                        AgBloqueHorario bloqueEfectivo = null;
                        if (aula != null && !string.IsNullOrWhiteSpace(aula.Jornada))
                        {
                            var fj = AgFranjaJornada.Resolve(aula.Jornada, horasEfectivas, diaIsoSingle);
                            if (fj.HasValue)
                            {
                                bloqueEfectivo = bloquesValidos.FirstOrDefault(b => b.DiaSemanaNumero == diaIsoSingle
                                    && string.Equals(b.Franja, fj.Value.Franja, StringComparison.OrdinalIgnoreCase)
                                    && Math.Abs(b.DuracionHoras - fj.Value.DuracionHoras) < 0.001);
                                if (bloqueEfectivo != null)
                                {
                                    gen.EsFijoTemporal = true;
                                }
                            }
                        }

                        if (bloqueEfectivo == null)
                        {
                            // Ronda 206: Exigir estrictamente la duración de sesión requerida (horasEfectivas), sin degradación a 8h en pregrado
                            var franjasSingle = bloquesValidos.Where(b => b.DiaSemanaNumero == diaIsoSingle && Math.Abs(b.DuracionHoras - horasEfectivas) < 0.001).ToList();
                            if (franjasSingle.Count == 0 && contexto.Bloques != null)
                            {
                                franjasSingle = contexto.Bloques.Where(b => b.DiaSemanaNumero == diaIsoSingle && Math.Abs(b.DuracionHoras - horasEfectivas) < 0.001).ToList();
                            }
                            if (franjasSingle.Count > 0)
                            {
                                bloqueEfectivo = franjasSingle[Math.Abs(asig.Id) % franjasSingle.Count];
                            }
                        }

                        if (bloqueEfectivo != null)
                        {
                            gen.AsignarBloque(bloqueEfectivo);
                            gen.HorasSemanales = bloqueEfectivo.DuracionHoras > 0 ? bloqueEfectivo.DuracionHoras : (double)horasEfectivas;
                        }
                        else
                        {
                            // Fase 1083: sin bloque de la duración del nivel → cuarentena; nunca bloque ajeno (I6)
                            gen.IdBloqueHorario = 0;
                            gen.DiaSemana = diaIsoSingle;
                            gen.HorasSemanales = horasEfectivas;
                            gen.EsVacante = 1;
                            gen.Estado = AgEstadoGen.Incompleto;
                            if (contexto.IdTerceroVacante > 0) gen.IdTercero = contexto.IdTerceroVacante;
                            gen.MotivoVacante = AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo();
                            LoggerHelper.WarningLimitado(
                                $"BloqueNivelInexistenteSingle|{contexto?.IdCorrida}|{gen.IdAula}|{diaIsoSingle}|{horasEfectivas}",
                                $"[Fabrica] Aula {gen.IdAula}: sin bloque de {horasEfectivas}h para día {diaIsoSingle}; gen en cuarentena (I6).");
                        }

                        // Fase 1099: la cuarentena I1 anula bloque y estado para impedir materialización indebida
                        if (cohorteSinPlan)
                        {
                            gen.IdBloqueHorario = 0;
                            gen.DiasPatron = string.Empty;
                            gen.Estado = AgEstadoGen.Incompleto;
                            gen.MotivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                        }

                        individuo.Genes.Add(gen);
                    }
                    else
                    {
                        var progPatron = aula != null ? contexto.Programas?.FirstOrDefault(p => p.Id == aula.IdPrograma) : null;
                        double unidadPatron = aula != null
                            ? AgUnidadesSemanales.HorasSesionAula(aula, AgNivelAcademicoCatalogo.Desde(progPatron?.Modalidad))
                            : 4.0;

                        var resPatron = _planificadorPatron.Construir(diasK, (int)Math.Ceiling(totalHoras), fechaInicio, fechaFin, contexto.EsFestivo, unidadPatron);

                        // Ronda 206 / Fase 1058 / Fase 1996: Si falla la construcción del patrón, registrar advertencia y marcar vacante
                        if (resPatron.IsFailure)
                        {
                            LoggerHelper.WarningLimitado(
                                $"PatronNoConstruible|{idCorrida}|{aula?.Id}|{asig?.Id}",
                                $"[AG] Patrón no construible en aula={aula?.Id}, asig={asig?.Id}, dias=[{string.Join(",", diasK)}], horas={totalHoras:0.#}, unidad={unidadPatron}: {resPatron.Error}");
                            esVacante = 1;
                            // Fase 2062: Asignar motivo no docente para evitar que compute falsamente como liberada por el AG en R15
                            motivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                            if (contexto.IdTerceroVacante > 0)
                            {
                                idDocente = contexto.IdTerceroVacante;
                            }
                        }

                        var patron = resPatron.IsSuccess ? resPatron.Value : null;
                        string strPatronSemanal = patron != null ? string.Join(",", patron.SesionesPorSemana) : string.Empty;
                        string strDiasPatron = string.Join(",", diasK);

                        for (int i = 0; i < diasK.Count; i++)
                        {
                            int diaIso = diasK[i];
                            AgBloqueHorario bloqueDia = null;
                            if (aula != null && !string.IsNullOrWhiteSpace(aula.Jornada))
                            {
                                var fj = AgFranjaJornada.Resolve(aula.Jornada, horasEfectivas, diaIso);
                                if (fj.HasValue)
                                {
                                    bloqueDia = bloquesValidos.FirstOrDefault(b => b.DiaSemanaNumero == diaIso
                                        && string.Equals(b.Franja, fj.Value.Franja, StringComparison.OrdinalIgnoreCase)
                                        && Math.Abs(b.DuracionHoras - fj.Value.DuracionHoras) < 0.001);
                                }
                            }

                            if (bloqueDia == null)
                            {
                                // Ronda 206: Exigir estrictamente la duración de sesión requerida (horasEfectivas), sin degradar a cualquier bloque
                                var franjasDia = bloquesValidos.Where(b => b.DiaSemanaNumero == diaIso && Math.Abs(b.DuracionHoras - horasEfectivas) < 0.001).ToList();
                                if (franjasDia.Count == 0 && contexto.Bloques != null)
                                {
                                    franjasDia = contexto.Bloques.Where(b => b.DiaSemanaNumero == diaIso && Math.Abs(b.DuracionHoras - horasEfectivas) < 0.001).ToList();
                                }

                                bloqueDia = franjasDia.Count > 0
                                    ? franjasDia[Math.Abs(asig.Id + i) % franjasDia.Count]
                                    : null;
                            }

                            var gen = new AgGen
                            {
                                IdAsignatura = asig.Id,
                                IdPrograma = asig.IdPrograma > 0 ? asig.IdPrograma : ((aula != null && aula.IdPrograma > 0) ? aula.IdPrograma : contexto.IdPrograma),
                                IdSede = idSede,
                                Semestre = (aula != null && !string.IsNullOrWhiteSpace(aula.Semestre)) ? aula.Semestre : (asig.Semestre ?? string.Empty),
                                Grupo = grupoEfectivo,
                                IdTercero = idDocente,
                                IdAula = idAula,
                                IndiceDiaPatron = i,
                                PatronSemanal = strPatronSemanal,
                                DiasPatron = strDiasPatron,
                                ClaveGrupo = claveGrupo,
                                TotalHorasAsignatura = totalHoras,
                                FechaInicioEstimada = fechaInicio,
                                FechaFinEstimada = fechaFin,
                                EsFijo = 0,
                                EsVacante = esVacante,
                                MotivoVacante = motivoVacante,
                                CandidatosPool = candidatosPool,
                                Estado = AgEstadoGen.Valido,
                                Subunidad = contexto.Subunidad
                            };

                            if (aula != null) gen.AsignarAula(aula);
                            gen.IdSede = idSede;
                            gen.Grupo = grupoEfectivo;
                            gen.ClaveGrupo = claveGrupo;

                            if (bloqueDia != null)
                            {
                                gen.AsignarBloque(bloqueDia);
                                gen.HorasSemanales = bloqueDia.DuracionHoras > 0 ? bloqueDia.DuracionHoras : (double)horasEfectivas;
                                if (aula != null && !string.IsNullOrWhiteSpace(aula.Jornada))
                                {
                                    gen.EsFijoTemporal = true;
                                }
                            }
                            else
                            {
                                // Fase 1071: Sin bloque de la duración del nivel: NO asignar bloque ajeno ni fallback (I6)
                                gen.IdBloqueHorario = 0;
                                gen.DiaSemana = diaIso;
                                gen.HorasSemanales = horasEfectivas;
                                gen.EsVacante = 1;
                                gen.Estado = AgEstadoGen.Incompleto;
                                if (contexto.IdTerceroVacante > 0) gen.IdTercero = contexto.IdTerceroVacante;
                                gen.MotivoVacante = AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo();
                                LoggerHelper.WarningLimitado(
                                    $"BloqueNivelInexistente|{contexto?.IdCorrida}|{gen.IdAula}|{diaIso}|{horasEfectivas}",
                                    $"[Fabrica] Aula {gen.IdAula}: sin bloque de {horasEfectivas}h para día {diaIso}; gen en cuarentena (I6).");
                            }

                            // Fase 414: Asignar fechas específicas precalculadas por el planificador a este gen
                            if (patron != null && patron.FechasValidas != null)
                            {
                                gen.FechasGen = patron.FechasValidas
                                    .Where(f => (f.DayOfWeek == DayOfWeek.Sunday ? 7 : (int)f.DayOfWeek) == diaIso)
                                    .ToList();
                            }

                            // Fase 416 & F651 & F977: Calcular horas que corresponden a este gen usando la duración de su sesión
                            int sesionesEsteDia = (gen.FechasGen != null && gen.FechasGen.Count > 0)
                                ? gen.FechasGen.Count
                                : gen.SesionesDelGen();

                            double unidadDia = gen.HorasSemanales > 0 ? gen.HorasSemanales : (double)horasEfectivas;
                            double cargaDia = totalHoras / Math.Max(1, diasK.Count);
                            cargaDia = Math.Max(unidadDia, Math.Round(cargaDia / unidadDia) * unidadDia);

                            gen.HorasGen = sesionesEsteDia > 0
                                ? sesionesEsteDia * unidadDia
                                : cargaDia;

                            // Fase 1099: la cuarentena I1 anula bloque y estado para impedir materialización indebida
                            if (cohorteSinPlan)
                            {
                                gen.IdBloqueHorario = 0;
                                gen.DiasPatron = string.Empty;
                                gen.Estado = AgEstadoGen.Incompleto;
                                if (aula == null || string.IsNullOrWhiteSpace(aula.DiasVentana) || gen.MotivoVacante != AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo())
                                {
                                    gen.MotivoVacante = AgMotivoVacante.SIN_PLAN_OLEADA.Codigo();
                                }
                            }

                            individuo.Genes.Add(gen);
                        }

                        // Fase 416 / Fase 432: Verificación y ajuste constructivo de Invariante I1 (Σ HorasGen == totalHoras)
                        double sumaGenes = individuo.Genes.Where(g => g.ClaveGrupo == claveGrupo).Sum(g => g.HorasGen);
                        if (Math.Abs(sumaGenes - totalHoras) > 0.001)
                        {
                            LoggerHelper.WarningLimitado(
                                $"I1Ajuste|{contexto?.IdCorrida}|{claveGrupo}",
                                $"[I1] Asig {asig.Id}: ΣHorasGen={sumaGenes} ≠ {totalHoras}; ajustando residuo de forma acotada");
                            double delta = totalHoras - sumaGenes;
                            foreach (var g in individuo.Genes.Where(g => g.ClaveGrupo == claveGrupo)
                                                             .OrderByDescending(g => g.HorasGen))
                            {
                                if (Math.Abs(delta) < 0.0001) break;
                                double nuevo = Math.Max(0.0, g.HorasGen + delta);
                                delta -= nuevo - g.HorasGen;
                                g.HorasGen = nuevo;
                            }
                        }
                    }

                    // Fase 1008: avanzar carril para la siguiente asignatura de la cohorte
                    idxAsig++;
                }
            }

            // Fase 1815: Conectar selección y aplicación grupal de disponibilidad docente en siembra
            if (contexto.PoolPorAsignatura != null && individuo.Genes != null && individuo.Genes.Count > 0)
            {
                var gruposSiembra = individuo.Genes
                    .Where(g => g.EsVacante == 0 && g.IdTercero > 0 && (contexto.IdTerceroVacante <= 0 || g.IdTercero != contexto.IdTerceroVacante))
                    .GroupBy(g => string.IsNullOrWhiteSpace(g.ClaveGrupo) ? $"{g.IdAsignatura}|{g.IdAula}|{g.Grupo}" : g.ClaveGrupo)
                    .ToList();

                foreach (var grp in gruposSiembra)
                {
                    var genesGrp = grp.ToList();
                    var primerGen = genesGrp[0];
                    int docActual = primerGen.IdTercero;

                    if (!AgAsignadorTercero.DisponibleGrupo(docActual, primerGen, individuo, contexto))
                    {
                        if (contexto.PoolPorAsignatura.TryGetValue(primerGen.IdAsignatura, out var poolAsig) && poolAsig != null)
                        {
                            var candidatos = poolAsig
                                .Where(p => p.Activo == 1 && (contexto.IdTerceroVacante <= 0 || p.IdTercero != contexto.IdTerceroVacante))
                                .OrderBy(p => p.Prioridad)
                                .ThenBy(p => p.VecesAsignada)
                                .ThenBy(p => p.IdTercero)
                                .ToList();

                            foreach (var cand in candidatos)
                            {
                                if (cand.IdTercero == docActual) continue;
                                if (AgAsignadorTercero.DisponibleGrupo(cand.IdTercero, primerGen, individuo, contexto))
                                {
                                    foreach (var g in genesGrp)
                                    {
                                        g.IdTercero = cand.IdTercero;
                                        g.EsVacante = 0;
                                        g.MotivoVacante = string.Empty;
                                    }
                                    break;
                                }
                            }
                            // Si ningún candidato alterno resulta compatible con el grupo y sus fechas,
                            // se conserva la asignación existente sin forzar vacante indebidamente.
                        }
                    }
                }
            }

            // Fase 481 & Fase 515: Trazabilidad de incidencias de semestre descartadas (deduplicada en AgDiagnosticoTraza)
            if (trazaEfectiva != null)
            {
                trazaEfectiva.Conteo("AsignaturasDescartadasPorSemestre", descartadasSemestre, 0);
                if (individuo.Genes.Count == 0 && contexto.Asignaturas != null && contexto.Asignaturas.Count > 0)
                {
                    trazaEfectiva.Advertencia("GenesVaciosPorSemestre", $"{descartadasSemestre} asignaturas descartadas por discrepancia de semestre entre aulas y pensum.");
                }
            }
            else if (descartadasSemestre > 0)
            {
                LoggerHelper.Debug($"[AgFabricaIndividuos] AsignaturasDescartadasPorSemestre: {descartadasSemestre}");
            }

            if (diagnosticoPrimeraSemilla)
            {
                foreach (var g in individuo.Genes)
                {
                    LoggerHelper.Debug($"[AG-RANURAS-TMP] SEMILLA corrida={idCorrida} aula={g.IdAula} asig={g.IdAsignatura} dia={g.DiaSemana} bloque={g.IdBloqueHorario} horas={g.HorasGen} fechas={g.FechasGen?.Count ?? 0} primera={g.FechasGen?.Select(d => (DateTime?)d).Min():yyyy-MM-dd} ultima={g.FechasGen?.Select(d => (DateTime?)d).Max():yyyy-MM-dd} rango={g.FechaInicioEstimada:yyyy-MM-dd}..{g.FechaFinEstimada:yyyy-MM-dd} estado={g.Estado}");
                }
            }
            return individuo;
        }

        /// <summary>
        /// Verifica la invariante de días reales mínimos sobre las ranuras efectivas de una asignatura (Fase 2632 / Fase 2639).
        /// Exige al menos 2 ranuras distintas (Dia, Franja) con Horas &gt; 0 y al menos 2 días ISO distintos reales,
        /// salvo la excepción canónica de sábado doble franja (6M+6T: todas las ranuras en día 6 con &gt;=2 franjas distintas).
        /// </summary>
        internal static bool CumpleDiasMinimosReales(IReadOnlyList<AgRanura> ranuras)
        {
            if (ranuras == null)
            {
                return false;
            }

            var validas = ranuras
                .Where(r => r != null && r.Dia >= 1 && r.Dia <= 7 && r.Horas > 0)
                .ToList();

            int ranurasDistintas = validas
                .Select(r => (r.Dia, Franja: (r.Franja ?? string.Empty).Trim().ToUpperInvariant()))
                .Distinct()
                .Count();

            if (ranurasDistintas < AgPatronDiasMinimos.MinimoDias)
            {
                return false;
            }

            int diasReales = validas.Select(r => r.Dia).Distinct().Count();
            if (diasReales >= AgPatronDiasMinimos.MinimoDias)
            {
                return true;
            }

            return diasReales == 1 && validas.All(r => r.Dia == 6);
        }

        /// <summary>
        /// Verifica simultáneamente la coherencia exacta de conjuntos entre diasK declarado, ranuras fechadas reales
        /// y la ventana del aula opcional (Fases 2637, 2639, 2642, 2643, 2644).
        /// Exige: (1) ranuras válidas distintas &gt;=2 con Horas &gt; 0, (2) todos los días de diasK en rango ISO [1..7]
        /// y dentro de ventanaAula cuando se suministra, y (3) igualdad exacta de conjuntos entre días de diasK y días
        /// de ranuras, conservando únicamente la excepción sábado doble franja (diasK={6} y ranuras=[6M, 6T]).
        /// </summary>
        internal static bool CumpleDiasMinimosReales(
            IReadOnlyList<int> diasK,
            IReadOnlyList<AgRanura> ranuras,
            IReadOnlyList<int> ventanaAula = null)
        {
            if (!CumpleDiasMinimosReales(ranuras))
            {
                return false;
            }

            if (diasK == null || diasK.Count == 0 || !diasK.All(d => d >= 1 && d <= 7))
            {
                return false;
            }

            var validas = ranuras.Where(r => r != null && r.Dia >= 1 && r.Dia <= 7 && r.Horas > 0).ToList();
            if (ventanaAula != null && ventanaAula.Count > 0)
            {
                if (!diasK.All(ventanaAula.Contains) || !validas.All(r => ventanaAula.Contains(r.Dia)))
                {
                    return false;
                }
            }

            var diasKDistintos = new HashSet<int>(diasK);
            var diasRanuras = new HashSet<int>(validas.Select(r => r.Dia));

            bool sabadoSimple = diasKDistintos.Count == 1
                && diasKDistintos.Contains(6)
                && diasRanuras.Count == 1
                && diasRanuras.Contains(6);

            if (diasRanuras.Count < AgPatronDiasMinimos.MinimoDias && !sabadoSimple)
            {
                return false;
            }

            return diasKDistintos.SetEquals(diasRanuras);
        }

        /// <summary>
        /// Evalúa si una fecha y bloque horario colisionan con la agenda de ocupación del aula (Fase 2634 / Fase 2648).
        /// Cuando ambos bloques tienen horario válido, decide exclusivamente por intersección de intervalos [Inicio, Fin),
        /// evitando falsos bloqueos por etiqueta de franja en intervalos disjuntos (p. ej. MANANA 08–12 vs MANANA 13–17).
        /// Solo cae a comparación de etiqueta de franja cuando falta información horaria válida.
        /// </summary>
        internal static bool OcupaEnAgenda(
            IEnumerable<(DateTime Fecha, TimeSpan Inicio, TimeSpan Fin, string Franja)> agenda,
            DateTime fecha,
            AgBloqueHorario bloqueRef,
            string franjaRef)
        {
            if (agenda == null)
            {
                return false;
            }

            DateTime dia = fecha.Date;
            bool refValido = bloqueRef != null && bloqueRef.EsHorarioValido;
            return agenda.Any(x =>
            {
                if (x.Fecha != dia)
                {
                    return false;
                }

                if (refValido && x.Inicio < x.Fin)
                {
                    return x.Inicio < bloqueRef.TimeSpanFin && bloqueRef.TimeSpanInicio < x.Fin;
                }

                return string.Equals(x.Franja, franjaRef, StringComparison.OrdinalIgnoreCase);
            });
        }

        /// <summary>
        /// Normaliza patrones declarados de un aula antes de invocar AgPlanificadorOleadas.Construir (Fase 2615 / Fase 2621).
        /// Fuente única compartida entre AgValidadorVentana (preflight) y AgFabricaIndividuos (fábrica) para garantizar
        /// paridad exacta entre el plan validado y el ejecutado:
        /// 1) Intersecta cada patrón con la ventana del aula (si no tiene días dentro de ventana, lo conserva para detección R8).
        /// 2) Si tiene 1 día efectivo en ventana de >=2 días (incluyendo LEGADO), expande a >=2 días mediante banda canónica
        ///    DiasKDe en ventanas de 5 días o AgPatronDiasMinimos.Normalizar determinista en el resto.
        /// </summary>
        /// <param name="aula">Aula objetivo con su ventana semanal.</param>
        /// <param name="patrones">Pares (IdAsignatura, Patron) crudos no automáticos.</param>
        /// <param name="contexto">Contexto del AG para resolver AgAulaAsignatura (origen de patrón en 5 días).</param>
        /// <returns>Diccionario normalizado listo para AgPlanificadorOleadas.Construir.</returns>
        internal static Dictionary<int, string> PrepararPatronesPlan(
            AgAula aula,
            IEnumerable<(int IdAsignatura, string Patron)> patrones,
            AgContexto contexto)
        {
            var resultado = new Dictionary<int, string>();
            if (aula == null || patrones == null)
            {
                return resultado;
            }

            var vPlan = AgCarriles.Ventana(aula.DiasVentana);
            foreach (var it in patrones)
            {
                if (string.IsNullOrWhiteSpace(it.Patron) || resultado.ContainsKey(it.IdAsignatura))
                {
                    continue;
                }

                string dp = it.Patron;
                if (vPlan != null && vPlan.Count >= AgPatronDiasMinimos.MinimoDias)
                {
                    var d = AgCarriles.Ventana(dp);
                    var dEfectivos = d != null ? d.Where(x => vPlan.Contains(x)).Distinct().ToList() : new List<int>();
                    // Solo expandir si tiene al menos 1 día efectivo dentro de la ventana y <2 días efectivos;
                    // si dEfectivos está vacío (patrón completamente fuera de ventana), preservarlo para que R8 lo bloquee.
                    if (dEfectivos.Count > 0 && AgPatronDiasMinimos.EsInsuficiente(dEfectivos))
                    {
                        AgAulaAsignatura aaIt = null;
                        if (contexto != null)
                        {
                            aaIt = (contexto.AulaAsignaturaPorAulaAsig != null && contexto.AulaAsignaturaPorAulaAsig.Count > 0)
                                ? (contexto.AulaAsignaturaPorAulaAsig.TryGetValue((aula.Id, it.IdAsignatura), out var exact) ? exact : null)
                                : (contexto.AulaAsignaturasPorId != null && contexto.AulaAsignaturasPorId.Count > 0 && contexto.AulaAsignaturasPorId.TryGetValue(it.IdAsignatura, out var def)
                                    ? def
                                    : contexto.AulaAsignaturas?.FirstOrDefault(x => x.IdAula == aula.Id && x.IdAsignatura == it.IdAsignatura));
                        }

                        IReadOnlyList<int> diasExpandidos = null;
                        if (aaIt != null && vPlan.Count == 5)
                        {
                            // En ventanas de 5 días conservar la banda canónica sin singleton (p. ej. {1,2,5}, {1,4,5}, {2,3}, {3,4})
                            var diasKCanon = AgPlanificadorPatronSemanal.DiasKDe(aaIt, aula, 0);
                            if (diasKCanon != null && diasKCanon.Count >= AgPatronDiasMinimos.MinimoDias)
                            {
                                diasExpandidos = diasKCanon;
                            }
                        }

                        if (diasExpandidos == null || diasExpandidos.Count < AgPatronDiasMinimos.MinimoDias)
                        {
                            diasExpandidos = AgPatronDiasMinimos.Normalizar(d, vPlan, completar: true);
                        }

                        if (diasExpandidos != null && diasExpandidos.Count >= AgPatronDiasMinimos.MinimoDias)
                        {
                            dp = string.Join(",", diasExpandidos);
                        }
                    }
                }

                resultado[it.IdAsignatura] = dp;
            }

            return resultado;
        }

        /// <summary>
        /// Clasifica el motivo por el cual una asignatura queda en condición de vacante (Fases 319, 2053, 2057, 2058).
        /// Prioridad descendente: POOL_VACIO / SIN_CANDIDATOS -> NO_CUMPLE_REQUISITOS -> SIN_DISPONIBILIDAD.
        /// </summary>
        public static AgMotivoVacante ClasificarMotivo(AgContexto c, Asignatura a)
            => ClasificarMotivo(c, a, a?.Semestre, a?.IdPrograma ?? 0);

        /// <summary>
        /// Sobrecarga con semestre y programa específicos de la cohorte/aula demandada (Fase 2058).
        /// Excluye el centinela vacante para no convertir falsamente SIN_CANDIDATOS en NO_CUMPLE_REQUISITOS (Fase 2057 / F1996).
        /// </summary>
        public static AgMotivoVacante ClasificarMotivo(AgContexto c, Asignatura a, string semestre, int idPrograma)
        {
            if (c == null || a == null) return AgMotivoVacante.SIN_CANDIDATOS;

            if (!c.PoolExiste(a.Id))
            {
                return (c.Docentes?.Count ?? 0) == 0 ? AgMotivoVacante.POOL_VACIO : AgMotivoVacante.SIN_CANDIDATOS;
            }

            int centinela = c.IdTerceroVacante;
            var filas = c.PoolPorAsignatura[a.Id];
            bool hayActivosReales = filas.Any(p => p.Activo == 1 && (centinela <= 0 || p.IdTercero != centinela));
            if (!hayActivosReales)
            {
                bool hayInactivosReales = filas.Any(p => p.Activo == 0 && (centinela <= 0 || p.IdTercero != centinela));
                return hayInactivosReales ? AgMotivoVacante.NO_CUMPLE_REQUISITOS : AgMotivoVacante.SIN_CANDIDATOS;
            }

            int progEfectivo = idPrograma > 0 ? idPrograma : a.IdPrograma;
            string semEfectivo = !string.IsNullOrWhiteSpace(semestre) ? semestre : a.Semestre;

            if (c.PoolHabilitado(a.Id, progEfectivo, semEfectivo).Count == 0)
            {
                return AgMotivoVacante.NO_CUMPLE_REQUISITOS;
            }

            return AgMotivoVacante.SIN_DISPONIBILIDAD;
        }
    }
}
