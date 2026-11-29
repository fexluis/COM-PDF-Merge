using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;

namespace ConversorPDF.XLL.Academic.Application.Services.Genetica
{
    /// <summary>
    /// Planificador determinista de cadena por carril para R6 (Fase 2371, Fase 2375, Fase 2377, Fase 2381, Fase 2383).
    /// Secuencia todas las asignaturas de un carril considerando capacidad real sobre fechas libres, colisiones externas,
    /// orden curricular estricto O(1), multi-gen independiente por día y anclas fijas basadas en fechas reales.
    /// </summary>
    internal static class AgPlanificadorCarril
    {
        private sealed class SujetoCarril
        {
            public int IdAsignatura { get; set; }
            public List<int> Indices { get; set; } = new List<int>();
            public int N { get; set; }
            public Dictionary<int, int> RequeridasPorDia { get; set; } = new Dictionary<int, int>();
            public bool EsFijo { get; set; }
            public DateTime? IniFijo { get; set; }
            public DateTime? FinFijo { get; set; }
        }

        /// <summary>
        /// Representa un gen asociado a su índice original en el individuo (Fase 2494).
        /// </summary>
        private sealed class GenCarril
        {
            public AgGen Gen { get; set; }
            public int Indice { get; set; }
        }

        /// <summary>
        /// Representa un slot discreto de fecha y franja horaria en el carril (Fase 2455).
        /// Permite asignar sesiones diferenciando franjas (6M vs 6T) sobre una misma fecha calendario.
        /// </summary>
        internal sealed class SlotCarril
        {
            public DateTime Fecha { get; set; }
            public string Franja { get; set; }
            public int Dia => AgInventarioRanuras.Iso(Fecha);
            public string Clave => Fecha.ToString("yyyyMMdd") + "|" + (Franja ?? string.Empty);
        }

        /// <summary>
        /// Planifica secuencialmente la cadena de asignaturas de un carril dentro de una cohorte (Fase 2372, Fase 2381).
        /// Fase 2445 / Fase 2450 / Fase 2451: Permite ventana ampliada y partición de ranuras de catálogo para resolución determinista de franjas (6M vs 6T).
        /// </summary>
        internal static AgResultadoPlanCarril Planificar(
            AgIndividuo ind,
            AgContexto ctx,
            string cohorte,
            string carril,
            string ventanaAmpliada = null,
            IReadOnlyList<IReadOnlyList<AgRanura>> particion = null)
        {
            if (ind?.Genes == null || ctx == null)
            {
                return new AgResultadoPlanCarril { Motivo = "SIN_CARRIL" };
            }

            var genesCarril = ind.Genes
                .Select((g, i) => new GenCarril { Gen = g, Indice = i })
                .Where(x => x.Gen.EsVacante == 0
                    && (string.Equals(AgCalendarioConflictos.Cohorte(x.Gen), cohorte, StringComparison.Ordinal)
                        || string.Equals($"{x.Gen.Semestre}-{x.Gen.Grupo}", cohorte, StringComparison.OrdinalIgnoreCase))
                    && string.Equals(AgCarriles.ClaveCarril(x.Gen), carril, StringComparison.Ordinal))
                .ToList();

            // FASE 2467: Carriles de 1 gen deben someterse a la validación de aula, ventana y capacidad; no atajo prematuro
            if (genesCarril.Count == 0)
            {
                return new AgResultadoPlanCarril { Motivo = "SIN_CARRIL" };
            }

            var inv = AgInventarioRanuras.Construir(ind, ctx, cohorte);
            var lane = inv?.Carriles?.FirstOrDefault(c => string.Equals(c.Clave, carril, StringComparison.Ordinal));
            if (lane == null)
            {
                return new AgResultadoPlanCarril { Motivo = "SIN_CARRIL" };
            }

            int idAulaV = genesCarril[0].Gen.IdAula;
            var aula = ctx.Aulas?.FirstOrDefault(a => a.Id == idAulaV);
            var diasAula = AgDiasVentana.Dias(aula?.DiasVentana);

            // FASE 2445 / FASE 2464: Si se suministra ventanaAmpliada ante fallo previo por capacidad o fechas, usar fechas válidas de la ventana ampliada respetando dias de aula
            var fechasValidas = lane.FechasValidas;
            if (!string.IsNullOrEmpty(ventanaAmpliada) && ctx.Ventana != null && ctx.Ventana.FechaInicio <= ctx.Ventana.FechaFin)
            {
                var diasAmp = AgDiasVentana.Dias(ventanaAmpliada)
                    .Where(d => diasAula.Count == 0 || diasAula.Contains(d))
                    .ToList();

                if (diasAmp.Count > 0)
                {
                    var validasAmp = new List<DateTime>();
                    for (var d = ctx.Ventana.FechaInicio.Date; d <= ctx.Ventana.FechaFin.Date; d = d.AddDays(1))
                    {
                        int diaIso = AgInventarioRanuras.Iso(d);
                        if (diasAmp.Contains(diaIso) && !ctx.EsFestivo(d))
                        {
                            validasAmp.Add(d);
                        }
                    }
                    if (validasAmp.Count > 0)
                    {
                        fechasValidas = validasAmp;
                    }
                }
            }

            var sujetos = genesCarril
                .GroupBy(x => x.Gen.IdAsignatura)
                .Select(grp =>
                {
                    var indices = grp.Select(x => x.Indice).OrderBy(i => ind.Genes[i].DiaSemana).ToList();
                    var reqDia = new Dictionary<int, int>();
                    foreach (var x in grp)
                    {
                        int dia = x.Gen.DiaSemana;
                        int nGen = (x.Gen.FechasGen != null && x.Gen.FechasGen.Count > 0)
                            ? x.Gen.FechasGen.Count
                            : (int)Math.Max(1, Math.Round(x.Gen.HorasGen / 4.0));
                        reqDia[dia] = reqDia.TryGetValue(dia, out int act) ? act + nGen : nGen;
                    }

                    int totalN = reqDia.Values.Sum();
                    bool fijo = grp.Any(x => x.Gen.EsFijo == 1);

                    DateTime? iniFijo = null;
                    DateTime? finFijo = null;
                    if (fijo)
                    {
                        foreach (var x in grp)
                        {
                            DateTime? iniG = x.Gen.FechaInicioEstimada ?? (x.Gen.FechasGen != null && x.Gen.FechasGen.Count > 0 ? (DateTime?)x.Gen.FechasGen.Min() : null);
                            DateTime? finG = x.Gen.FechaFinEstimada ?? (x.Gen.FechasGen != null && x.Gen.FechasGen.Count > 0 ? (DateTime?)x.Gen.FechasGen.Max() : null);
                            if (iniG.HasValue && (!iniFijo.HasValue || iniG.Value < iniFijo.Value)) iniFijo = iniG;
                            if (finG.HasValue && (!finFijo.HasValue || finG.Value > finFijo.Value)) finFijo = finG;
                        }
                    }

                    return new SujetoCarril
                    {
                        IdAsignatura = grp.Key,
                        Indices = indices,
                        N = totalN,
                        RequeridasPorDia = reqDia,
                        EsFijo = fijo,
                        IniFijo = iniFijo,
                        FinFijo = finFijo
                    };
                })
                .ToList();

            int reqTotal = sujetos.Sum(s => s.N);

            // Deducción previa de ocupación externa para medir capacidad real sobre ranuras libres (Fase 2383 / Fase 2455)
            var indicesCadena = new HashSet<int>(genesCarril.Select(x => x.Indice));
            var ocupadasFuera = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < ind.Genes.Count; i++)
            {
                if (indicesCadena.Contains(i)) continue;
                var g = ind.Genes[i];
                if (g.EsVacante != 0) continue;

                bool mismaAula = g.IdAula == idAulaV;
                bool mismaCohorte = string.Equals(AgCalendarioConflictos.Cohorte(g), cohorte, StringComparison.Ordinal)
                    || string.Equals($"{g.Semestre}-{g.Grupo}", cohorte, StringComparison.OrdinalIgnoreCase);
                if (!mismaAula && !mismaCohorte) continue;

                string franjaG = FranjaDeGen(g, ctx);
                foreach (var f in AgInventarioRanuras.FechasDeGen(g))
                {
                    ocupadasFuera.Add(f.Date.ToString("yyyyMMdd") + "|" + franjaG);
                    if (string.IsNullOrEmpty(franjaG))
                    {
                        ocupadasFuera.Add(f.Date.ToString("yyyyMMdd") + "|");
                    }
                }
            }

            int diasCarril = sujetos
                .SelectMany(s => s.RequeridasPorDia.Keys)
                .Distinct()
                .Count();
            int sesionesPorSemana = Math.Max(1, diasCarril > 0 ? diasCarril : 2);

            // FASE 2457 / FASE 2461 / FASE 2470 / FASE 2479: Filtrar toda banda de la partición por dias permitidos del aula
            IReadOnlyList<AgRanura> ranurasPermitidas = null;
            if (particion != null && particion.Count > 0)
            {
                var particionAula = particion
                    .Select(b => (IReadOnlyList<AgRanura>)b.Where(r => diasAula.Count == 0 || diasAula.Contains(r.Dia)).ToList())
                    .Where(b => b.Count > 0)
                    .ToList();

                var bandaUnica = particionAula.FirstOrDefault(banda =>
                    genesCarril.All(x =>
                    {
                        string franjaG = FranjaDeGen(x.Gen, ctx);
                        return banda.Any(r => r.Dia == x.Gen.DiaSemana &&
                            (string.IsNullOrEmpty(franjaG) || string.IsNullOrEmpty(r.Franja) ||
                             string.Equals(r.Franja, franjaG, StringComparison.OrdinalIgnoreCase)));
                    }));

                if (bandaUnica != null)
                {
                    ranurasPermitidas = bandaUnica;
                }
                else
                {
                    var bandasAfines = particionAula
                        .Where(b => genesCarril.Any(x =>
                        {
                            string franjaG = FranjaDeGen(x.Gen, ctx);
                            return b.Any(r => r.Dia == x.Gen.DiaSemana &&
                                (string.IsNullOrEmpty(franjaG) || string.IsNullOrEmpty(r.Franja) ||
                                 string.Equals(r.Franja, franjaG, StringComparison.OrdinalIgnoreCase)));
                        })).ToList();

                    if (bandasAfines.Count > 0)
                    {
                        ranurasPermitidas = bandasAfines.SelectMany(b => b).Distinct().ToList();
                    }
                    else
                    {
                        var diasSujetos = sujetos.SelectMany(s => s.RequeridasPorDia.Keys).Distinct().ToList();
                        ranurasPermitidas = particionAula.FirstOrDefault(b => diasSujetos.All(d => b.Any(r => r.Dia == d)))
                            ?? particionAula.FirstOrDefault(b => diasSujetos.Any(d => b.Any(r => r.Dia == d)))
                            ?? particionAula.FirstOrDefault()
                            ?? (IReadOnlyList<AgRanura>)new List<AgRanura>();
                    }
                }
            }

            // FASE 2455 / FASE 2456 / FASE 2465 / FASE 2468: Construir modelo de ranuras por fecha + franja (bloqueo legacy por fecha completa)
            var libres = new List<SlotCarril>();
            foreach (var f in fechasValidas.OrderBy(d => d))
            {
                int dia = AgInventarioRanuras.Iso(f);

                if (ranurasPermitidas == null)
                {
                    string prefijo = f.Date.ToString("yyyyMMdd") + "|";
                    bool ocupada = ocupadasFuera.Any(k => k.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase));
                    if (ocupada) continue;
                    libres.Add(new SlotCarril { Fecha = f, Franja = null });
                    continue;
                }

                foreach (var r in ranurasPermitidas.Where(x => x.Dia == dia))
                {
                    string franjaR = (r.Franja ?? string.Empty).Trim().ToUpperInvariant();
                    string clave = f.Date.ToString("yyyyMMdd") + "|" + franjaR;
                    string claveGenerica = f.Date.ToString("yyyyMMdd") + "|";
                    bool bloqueada = ocupadasFuera.Contains(clave) || ocupadasFuera.Contains(claveGenerica);
                    if (bloqueada)
                    {
                        continue;
                    }
                    libres.Add(new SlotCarril { Fecha = f, Franja = r.Franja });
                }
            }

            if (libres.Count == 0)
            {
                return new AgResultadoPlanCarril
                {
                    Motivo = "SIN_FECHAS",
                    SesionesRequeridas = reqTotal,
                    SesionesDisponibles = 0,
                    SesionesPorSemana = sesionesPorSemana
                };
            }

            int semanasDisp = sujetos.SelectMany(s => s.RequeridasPorDia.Keys)
                .Distinct()
                .Select(d => libres.Count(s => s.Dia == d))
                .DefaultIfEmpty(0)
                .Max();

            // Fase 2402, Fase 2406, Fase 2455: Capacidad real en ranuras disponibles
            int capacidadTotal = libres.Count;
            if (reqTotal > capacidadTotal)
            {
                return new AgResultadoPlanCarril
                {
                    Motivo = "CAPACIDAD",
                    SesionesRequeridas = reqTotal,
                    SesionesDisponibles = capacidadTotal,
                    SesionesPorSemana = sesionesPorSemana
                };
            }

            // FASE 2473: Si algún sujeto requiere días no permitidos por el aula, motivo contractual es SIN_FECHAS
            if (diasAula.Count > 0)
            {
                foreach (var s in sujetos)
                {
                    if (s.EsFijo) continue;
                    foreach (var kvp in s.RequeridasPorDia)
                    {
                        if (!diasAula.Contains(kvp.Key))
                        {
                            return new AgResultadoPlanCarril
                            {
                                Motivo = "SIN_FECHAS",
                                SesionesRequeridas = kvp.Value,
                                SesionesDisponibles = 0,
                                SesionesPorSemana = sesionesPorSemana
                            };
                        }
                    }
                }
            }

            var fijos = sujetos.Where(s => s.EsFijo).ToList();
            for (int i = 0; i < fijos.Count; i++)
            {
                for (int j = i + 1; j < fijos.Count; j++)
                {
                    if (fijos[i].IniFijo.HasValue && fijos[i].FinFijo.HasValue &&
                        fijos[j].IniFijo.HasValue && fijos[j].FinFijo.HasValue &&
                        fijos[i].RequeridasPorDia.Keys.Any(d => fijos[j].RequeridasPorDia.ContainsKey(d)))
                    {
                        if (fijos[i].IniFijo.Value < fijos[j].FinFijo.Value && fijos[j].IniFijo.Value < fijos[i].FinFijo.Value)
                        {
                            return new AgResultadoPlanCarril
                            {
                                Motivo = "FIJO",
                                SesionesRequeridas = reqTotal,
                                SesionesDisponibles = semanasDisp,
                                SesionesPorSemana = sesionesPorSemana
                            };
                        }
                    }
                }
            }

            // FASE 2504 / FASE 2506 / FASE 2508 / FASE 2509 / FASE 2515 / FASE 2553 / FASE 2555:
            // Construir clavesFijasPre desde todos los genes de sujetos fijos para evitar que genes secundarios queden libres
            var clavesFijasPre = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var s in sujetos.Where(s => s.EsFijo))
            {
                foreach (int idx in s.Indices)
                {
                    if (idx < 0 || idx >= ind.Genes.Count) continue;
                    var g = ind.Genes[idx];
                    string franja = FranjaDeGen(g, ctx);

                    var fechasFijas = AgInventarioRanuras.FechasDeGen(g).ToList();
                    if (fechasFijas.Count == 0)
                    {
                        DateTime? ini = g.FechaInicioEstimada ?? s.IniFijo;
                        DateTime? fin = g.FechaFinEstimada ?? s.FinFijo;

                        if (ini.HasValue && fin.HasValue)
                        {
                            int totalDias = (fin.Value.Date - ini.Value.Date).Days;
                            if (totalDias >= 0)
                            {
                                fechasFijas = Enumerable
                                    .Range(0, totalDias + 1)
                                    .Select(i => ini.Value.Date.AddDays(i))
                                    .ToList();
                            }
                        }
                    }

                    foreach (var f in fechasFijas)
                    {
                        clavesFijasPre.Add(f.Date.ToString("yyyyMMdd") + "|" + franja);
                        if (string.IsNullOrEmpty(franja))
                        {
                            clavesFijasPre.Add(f.Date.ToString("yyyyMMdd") + "|");
                        }
                    }
                }
            }

            var slotsAsignables = libres
                .Where(slot => !ColisionaConFijo(slot, clavesFijasPre))
                .ToList();

            string ultimoMotivo = string.Empty;
            int ultReq = reqTotal;
            int ultDisp = 0;

            foreach (var orden in GenerarOrdenes(sujetos, idAulaV, ctx))
            {
                // Prevalidación local al orden permutado usando la misma colección de slots que AsignarCadena:
                // FASE 2501: Eliminado parámetro muerto sesionesPorSemana
                // FASE 2545: Pasar clavesFijasPre para que ValidarCapacidadOrden descarte las mismas colisiones y fijos
                if (!ValidarCapacidadOrden(orden, genesCarril, slotsAsignables, clavesFijasPre, ctx, out var motOrden, out int rOrden, out int dOrden))
                {
                    ultimoMotivo = motOrden;
                    ultReq = rOrden;
                    ultDisp = dOrden;
                    continue;
                }

                var clon = ind.Clonar();
                if (AsignarCadena(clon, sujetos, orden, slotsAsignables, clavesFijasPre, ctx, ranurasPermitidas, out var motivo))
                {
                    return new AgResultadoPlanCarril
                    {
                        Factible = true,
                        Individuo = clon,
                        SesionesRequeridas = reqTotal,
                        SesionesDisponibles = semanasDisp,
                        SesionesPorSemana = sesionesPorSemana
                    };
                }
                if (!string.IsNullOrEmpty(motivo))
                {
                    ultimoMotivo = motivo;
                }
            }

            return new AgResultadoPlanCarril
            {
                Motivo = !string.IsNullOrEmpty(ultimoMotivo) ? ultimoMotivo : "SIN_ORDEN",
                SesionesRequeridas = ultReq,
                SesionesDisponibles = ultDisp,
                SesionesPorSemana = sesionesPorSemana
            };
        }

        private static bool ValidarCapacidadOrden(
            List<SujetoCarril> orden,
            List<GenCarril> genesCarril,
            List<SlotCarril> slotsDisponibles,
            HashSet<string> clavesFijas,
            AgContexto ctx,
            out string motivoFallo,
            out int req,
            out int disp)
        {
            motivoFallo = string.Empty;
            req = 0;
            disp = 0;

            if (slotsDisponibles == null || slotsDisponibles.Count == 0)
            {
                if (orden.All(s => s.EsFijo)) return true;
                motivoFallo = "SIN_FECHAS";
                return false;
            }

            var usadas = new HashSet<string>(StringComparer.Ordinal);
            DateTime cursor = slotsDisponibles[0].Fecha.Date;
            bool hayMoviles = false;

            foreach (var s in orden)
            {
                if (s.EsFijo)
                {
                    if (s.FinFijo.HasValue && s.FinFijo.Value.Date >= cursor)
                    {
                        DateTime fin = s.FinFijo.Value.Date;
                        bool haySlotRestante = slotsDisponibles.Any(slot =>
                            slot.Fecha.Date == fin &&
                            !usadas.Contains(slot.Clave) &&
                            !ColisionaConFijo(slot, clavesFijas));
                        cursor = haySlotRestante ? fin : fin.AddDays(1);
                    }
                    continue;
                }

                hayMoviles = true;
                DateTime cursorS = cursor;
                var fechasSujeto = new List<DateTime>();

                foreach (var kvp in s.RequeridasPorDia.OrderBy(x => x.Key))
                {
                    int dia = kvp.Key;
                    int nReq = kvp.Value;

                    var franjasSujeto = genesCarril
                        .Where(x => x.Gen.IdAsignatura == s.IdAsignatura && x.Gen.DiaSemana == dia)
                        .Select(x => FranjaDeGen(x.Gen, ctx))
                        .Where(f => !string.IsNullOrEmpty(f))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList();

                    // FASE 2545: Prevalidación filtra por cursorS, franja, usadas y ColisionaConFijo con clavesFijas
                    var slotsCandidatos = slotsDisponibles
                        .Where(slot => slot.Fecha.Date >= cursorS &&
                                       slot.Dia == dia &&
                                       !usadas.Contains(slot.Clave) &&
                                       !ColisionaConFijo(slot, clavesFijas) &&
                                       (franjasSujeto.Count == 0 || string.IsNullOrEmpty(slot.Franja) ||
                                        franjasSujeto.Any(f => string.Equals(slot.Franja, f, StringComparison.OrdinalIgnoreCase))))
                        .ToList();

                    int dispFranja = slotsCandidatos.Count;
                    if (nReq > dispFranja)
                    {
                        motivoFallo = "SIN_FECHAS";
                        req = nReq;
                        disp = dispFranja;
                        return false;
                    }

                    var seleccionados = slotsCandidatos.Take(nReq).ToList();
                    foreach (var slot in seleccionados)
                    {
                        usadas.Add(slot.Clave);
                        fechasSujeto.Add(slot.Fecha.Date);
                    }

                    if (seleccionados.Count > 0)
                    {
                        cursorS = seleccionados[seleccionados.Count - 1].Fecha.Date;
                    }
                }

                if (fechasSujeto.Count > 0)
                {
                    DateTime ultima = fechasSujeto.Max();
                    bool haySlotRestante = slotsDisponibles.Any(sl =>
                        sl.Fecha.Date == ultima &&
                        !usadas.Contains(sl.Clave));

                    cursor = haySlotRestante ? ultima : ultima.AddDays(1);
                }
            }

            if (!hayMoviles) return true;
            return true;
        }

        private static IEnumerable<List<SujetoCarril>> GenerarOrdenes(
            List<SujetoCarril> sujetos, int idAula, AgContexto ctx)
        {
            // Búsqueda O(1) de orden curricular vía diccionario indexado (Fase 2381)
            int OrdenCurricular(SujetoCarril s)
            {
                if (ctx?.AulaAsignaturaPorAulaAsig != null &&
                    ctx.AulaAsignaturaPorAulaAsig.TryGetValue((idAula, s.IdAsignatura), out var rel) &&
                    rel.OrdenCurricular > 0)
                {
                    return rel.OrdenCurricular;
                }
                if (ctx?.AulaAsignaturas != null)
                {
                    var relFallback = ctx.AulaAsignaturas.FirstOrDefault(aa => aa.IdAula == idAula && aa.IdAsignatura == s.IdAsignatura);
                    if (relFallback != null && relFallback.OrdenCurricular > 0) return relFallback.OrdenCurricular;
                }
                return int.MaxValue;
            }

            bool hayOrden = sujetos.Any(s => OrdenCurricular(s) != int.MaxValue);

            // 1. Orden curricular oficial (Fase 2377, Fase 2381)
            yield return sujetos.OrderBy(OrdenCurricular).ThenBy(s => s.IdAsignatura).ToList();

            // 2. Orden original en individuo
            yield return sujetos.ToList();

            // Permutaciones sólo permitidas si no existe orden curricular explícito que proteger (Fase 2381)
            if (!hayOrden)
            {
                yield return sujetos.OrderByDescending(s => s.N).ThenBy(s => s.IdAsignatura).ToList();
                yield return sujetos.OrderBy(s => s.N).ThenBy(s => s.IdAsignatura).ToList();

                if (sujetos.Count <= 5)
                {
                    foreach (var p in Permutaciones(sujetos))
                    {
                        yield return p;
                    }
                }
            }
        }

        private static IEnumerable<List<T>> Permutaciones<T>(List<T> lista)
        {
            if (lista.Count <= 1)
            {
                yield return lista;
                yield break;
            }

            for (int i = 0; i < lista.Count; i++)
            {
                var elemento = lista[i];
                var restantes = new List<T>(lista);
                restantes.RemoveAt(i);
                foreach (var sub in Permutaciones(restantes))
                {
                    var res = new List<T> { elemento };
                    res.AddRange(sub);
                    yield return res;
                }
            }
        }

        private static bool AsignarCadena(
            AgIndividuo clon,
            List<SujetoCarril> todosSujetos,
            List<SujetoCarril> orden,
            List<SlotCarril> libres,
            HashSet<string> clavesFijas,
            AgContexto ctx,
            IReadOnlyList<AgRanura> ranurasPermitidas,
            out string motivoFallo)
        {
            motivoFallo = string.Empty;

            // FASE 2498: Proteger contra lista de slots libres vacía cuando todos los sujetos son fijos
            if (libres == null || libres.Count == 0)
            {
                return orden.All(s => s.EsFijo);
            }

            var usadas = new HashSet<string>(StringComparer.Ordinal);
            DateTime cursor = libres[0].Fecha.Date;

            foreach (var sujeto in orden)
            {
                if (sujeto.EsFijo)
                {
                    if (sujeto.FinFijo.HasValue && sujeto.FinFijo.Value.Date >= cursor)
                    {
                        DateTime fin = sujeto.FinFijo.Value.Date;
                        bool haySlotRestante = libres.Any(s =>
                            s.Fecha.Date == fin &&
                            !usadas.Contains(s.Clave) &&
                            !ColisionaConFijo(s, clavesFijas));
                        cursor = haySlotRestante ? fin : fin.AddDays(1);
                    }
                    continue;
                }

                DateTime cursorS = cursor;
                bool exitoSujeto = true;
                var fechasDelSujeto = new List<DateTime>();

                foreach (int idx in sujeto.Indices.OrderBy(i => clon.Genes[i].DiaSemana))
                {
                    if (idx < 0 || idx >= clon.Genes.Count)
                    {
                        motivoFallo = "SIN_ORDEN";
                        return false;
                    }
                    var g = clon.Genes[idx];
                    int n = (g.FechasGen != null && g.FechasGen.Count > 0)
                        ? g.FechasGen.Count
                        : (int)Math.Max(1, Math.Round(g.HorasGen / 4.0));

                    string franjaG = FranjaDeGen(g, ctx);

                    var fechasGen = new List<DateTime>();
                    foreach (var slot in libres.Where(d => d.Fecha.Date >= cursorS))
                    {
                        if (slot.Dia != g.DiaSemana) continue;
                        if (usadas.Contains(slot.Clave)) continue;

                        if (!string.IsNullOrEmpty(franjaG) &&
                            !string.IsNullOrEmpty(slot.Franja) &&
                            !string.Equals(slot.Franja, franjaG, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        // Fase 2451 / Fase 2456: Si se requiere validar franjas de catálogo para sábado (6M vs 6T)
                        if (ranurasPermitidas != null && g.DiaSemana == 6 && !string.IsNullOrEmpty(franjaG))
                        {
                            if (!ranurasPermitidas.Any(r => r.Dia == 6 && string.Equals(r.Franja, franjaG, StringComparison.OrdinalIgnoreCase)))
                            {
                                continue;
                            }
                        }

                        // FASE 2503 / FASE 2506 / FASE 2510: Helper único de colisión fija
                        if (ColisionaConFijo(slot, clavesFijas))
                        {
                            continue;
                        }

                        fechasGen.Add(slot.Fecha);
                        usadas.Add(slot.Clave);
                        if (fechasGen.Count == n) break;
                    }

                    if (fechasGen.Count < n)
                    {
                        motivoFallo = "SIN_FECHAS";
                        exitoSujeto = false;
                        break;
                    }

                    foreach (var f in fechasGen)
                    {
                        fechasDelSujeto.Add(f);
                    }

                    g.FechasGen = fechasGen;
                    g.FechaInicioEstimada = fechasGen.Min();
                    g.FechaFinEstimada = fechasGen.Max();
                    // FASE 2462: Cursor intra-sujeto se mantiene en la misma fecha para permitir múltiples franjas en el mismo día (6M vs 6T)
                    cursorS = fechasGen[fechasGen.Count - 1].Date;
                }

                if (!exitoSujeto) return false;
                if (fechasDelSujeto.Count > 0)
                {
                    // FASE 2474: Permitir que el siguiente sujeto use ranuras restantes en la misma fecha (ej. 6M y 6T conviven en el mismo sábado)
                    DateTime ultima = fechasDelSujeto.Max().Date;
                    bool haySlotRestante = libres.Any(s =>
                        s.Fecha.Date == ultima &&
                        !usadas.Contains(s.Clave));

                    cursor = haySlotRestante ? ultima : ultima.AddDays(1);
                }
            }

            return true;
        }

        private static bool ColisionaConFijo(SlotCarril slot, HashSet<string> clavesFijas)
        {
            if (slot == null || clavesFijas == null || clavesFijas.Count == 0) return false;
            string fecha = slot.Fecha.ToString("yyyyMMdd");
            return clavesFijas.Contains(slot.Clave) ||
                   clavesFijas.Contains(fecha + "|");
        }

        private static string FranjaDeGen(AgGen g, AgContexto ctx)
        {
            if (g == null || g.IdBloqueHorario <= 0) return string.Empty;
            string f = string.Empty;
            if (ctx?.BloquesPorId != null && ctx.BloquesPorId.TryGetValue(g.IdBloqueHorario, out var b) && b != null)
            {
                f = (b.Franja ?? string.Empty).Trim().ToUpperInvariant();
            }
            else
            {
                f = (ctx?.Bloques?.FirstOrDefault(bl => bl.Id == g.IdBloqueHorario)?.Franja ?? string.Empty).Trim().ToUpperInvariant();
            }
            if (f == "6M") return AgFranjaJornada.MANANA;
            if (f == "6T") return AgFranjaJornada.TARDE;
            return f;
        }
    }
}
