using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;

namespace ConversorPDF.XLL.Academic.Application.Services
{
    /// <summary>
    /// Servicio puro de aplicación para detectar solapes de programación entre sesiones académicas
    /// por misma cohorte (distinta asignatura) o por mismo salón físico (<c>IdAula &gt; 0</c>).
    /// Las sesiones en modalidad Plataforma (y sus alias legados Virtual, En línea, E-learning)
    /// quedan excluidas bilateralmente del análisis (Regla 0 — Rondas 610–614, Fases 2666–2688).
    /// </summary>
    public static class SesionSolapeAnalyzer
    {
        private sealed class SesionAnalizable
        {
            public SesionListItem Sesion { get; set; }
            public FranjaHoraria Franja { get; set; }
            public string ClaveCohorte { get; set; }
            public string ClaveSalon { get; set; }
        }

        private sealed class SolapePar
        {
            public SesionAnalizable ItemA { get; set; }
            public SesionAnalizable ItemB { get; set; }
            public DateTime Fecha { get; set; }
            public TipoSolapeSesion Tipo { get; set; }
        }

        /// <summary>
        /// Analiza una colección de sesiones y devuelve, por cada <c>IdSesion &gt; 0</c> con fecha,
        /// la lista de solapes detectados. Las sesiones Plataforma aparecen con lista vacía.
        /// </summary>
        /// <param name="sesiones">Sesiones visibles a analizar.</param>
        /// <returns>Diccionario indexado por <c>IdSesion</c> con los solapes encontrados.</returns>
        public static Dictionary<int, List<SolapeSesionInfo>> Analizar(IEnumerable<SesionListItem> sesiones)
        {
            return Analizar(sesiones, out _, out _, out _);
        }

        /// <summary>
        /// Analiza una colección de sesiones devolviendo los solapes por <c>IdSesion</c> y los conteos
        /// separados de sesiones no-Plataforma con horario ilegible, sin fecha y sin cohorte verificable
        /// (Fases 2673 y 2683).
        /// </summary>
        /// <param name="sesiones">Sesiones visibles a analizar.</param>
        /// <param name="sesionesSinHorarioLegible">Cantidad de sesiones no-Plataforma con fecha cuyo horario no pudo parsearse.</param>
        /// <param name="sesionesSinFecha">Cantidad de sesiones no-Plataforma que carecen de fecha asignada.</param>
        /// <param name="sesionesSinCohorte">Cantidad de sesiones analizables sin dimensiones mínimas de cohorte (<c>Semestre</c> o sede).</param>
        /// <returns>Diccionario indexado por <c>IdSesion</c> con los solapes encontrados.</returns>
        public static Dictionary<int, List<SolapeSesionInfo>> Analizar(
            IEnumerable<SesionListItem> sesiones,
            out int sesionesSinHorarioLegible,
            out int sesionesSinFecha,
            out int sesionesSinCohorte)
        {
            var resultado = new Dictionary<int, List<SolapeSesionInfo>>();
            sesionesSinHorarioLegible = 0;
            sesionesSinFecha = 0;
            sesionesSinCohorte = 0;

            var todas = (sesiones ?? Enumerable.Empty<SesionListItem>())
                .Where(s => s != null)
                .ToList();

            var analizables = new List<SesionAnalizable>();

            foreach (var sesion in todas)
            {
                // Fase 2672: solo sesiones con IdSesion > 0 tienen identidad estable en el diccionario resultado.
                if (sesion.IdSesion > 0 && sesion.FechaSesion.HasValue && !resultado.ContainsKey(sesion.IdSesion))
                {
                    resultado[sesion.IdSesion] = new List<SolapeSesionInfo>();
                }

                // Regla 0: Plataforma (incluye Virtual / En línea / E-learning) queda excluida bilateralmente.
                if (ModalidadTutoriaCatalog.EsPlataforma(sesion.Modalidad))
                {
                    continue;
                }

                // Fase 2673: separar sesiones sin fecha de sesiones con horario ilegible.
                if (!sesion.FechaSesion.HasValue)
                {
                    sesionesSinFecha++;
                    continue;
                }

                var franjaResult = HorarioSesionParser.TryParse(sesion.HorarioSesion);
                if (franjaResult.IsFailure)
                {
                    sesionesSinHorarioLegible++;
                    continue;
                }

                // Fase 2672: sin identidad estable no se atribuyen alertas ni se mezclan filas en clave 0.
                if (sesion.IdSesion <= 0)
                {
                    continue;
                }

                string claveCohorte = ConstruirClaveCohorte(sesion);
                if (string.IsNullOrEmpty(claveCohorte))
                {
                    // Fase 2683: contabilizar sesiones analizables omitidas de MismaCohorte por falta de dimensiones.
                    sesionesSinCohorte++;
                }

                analizables.Add(new SesionAnalizable
                {
                    Sesion = sesion,
                    Franja = franjaResult.Value,
                    ClaveCohorte = claveCohorte,
                    ClaveSalon = ConstruirClaveSalon(sesion)
                });
            }

            var solapesPorPar = new Dictionary<(int IdMenor, int IdMayor), SolapePar>();

            // Fase 2675 y 2678: agrupar por (Fecha, ClaveCohorte) omitiendo sesiones sin identidad de cohorte verificable.
            foreach (var grupoCohorte in analizables
                .Where(x => !string.IsNullOrEmpty(x.ClaveCohorte))
                .GroupBy(x => (Fecha: x.Sesion.FechaSesion.Value.Date, Clave: x.ClaveCohorte)))
            {
                var delGrupo = grupoCohorte.ToList();

                for (int i = 0; i < delGrupo.Count; i++)
                {
                    var itemA = delGrupo[i];
                    var a = itemA.Sesion;

                    for (int j = i + 1; j < delGrupo.Count; j++)
                    {
                        var itemB = delGrupo[j];
                        var b = itemB.Sesion;

                        if (!SonParesComparables(a, b, itemA.Franja, itemB.Franja))
                        {
                            continue;
                        }

                        // Regla 3 acotada a MismaCohorte (Fase 2670): misma asignatura en misma cohorte no
                        // genera solape de cohorte, sin impedir detectar MismoSalon en la pasada de aulas.
                        if (EsMismaAsignatura(a, b))
                        {
                            continue;
                        }

                        RegistrarSolapePar(solapesPorPar, itemA, itemB, grupoCohorte.Key.Fecha, TipoSolapeSesion.MismaCohorte);
                    }
                }
            }

            // Fase 2670, 2671, 2675: agrupar por (Fecha, ClaveSalon) solo para aulas físicas (IdAula > 0).
            foreach (var grupoSalon in analizables
                .Where(x => x.Sesion.IdAula > 0)
                .GroupBy(x => (Fecha: x.Sesion.FechaSesion.Value.Date, Clave: x.ClaveSalon)))
            {
                var delGrupo = grupoSalon.ToList();

                for (int i = 0; i < delGrupo.Count; i++)
                {
                    var itemA = delGrupo[i];
                    var a = itemA.Sesion;

                    for (int j = i + 1; j < delGrupo.Count; j++)
                    {
                        var itemB = delGrupo[j];
                        var b = itemB.Sesion;

                        if (!SonParesComparables(a, b, itemA.Franja, itemB.Franja))
                        {
                            continue;
                        }

                        RegistrarSolapePar(solapesPorPar, itemA, itemB, grupoSalon.Key.Fecha, TipoSolapeSesion.MismoSalon);
                    }
                }
            }

            foreach (var par in solapesPorPar.Values)
            {
                resultado[par.ItemA.Sesion.IdSesion].Add(
                    CrearDetalleContraparte(par.ItemB.Sesion, par.ItemB.ClaveSalon, par.Tipo, par.Fecha));
                resultado[par.ItemB.Sesion.IdSesion].Add(
                    CrearDetalleContraparte(par.ItemA.Sesion, par.ItemA.ClaveSalon, par.Tipo, par.Fecha));
            }

            return resultado;
        }

        private static bool SonParesComparables(
            SesionListItem a,
            SesionListItem b,
            FranjaHoraria franjaA,
            FranjaHoraria franjaB)
        {
            if (ReferenceEquals(a, b))
            {
                return false;
            }

            if (a.IdSesion <= 0 || b.IdSesion <= 0 || a.IdSesion == b.IdSesion)
            {
                return false;
            }

            // Regla 4: sesiones de corridas AG distintas no se comparan entre sí.
            if (a.IdCorrida > 0 && b.IdCorrida > 0 && a.IdCorrida != b.IdCorrida)
            {
                return false;
            }

            // Regla 6: criterio temporal estricto (inicioA < finB && inicioB < finA).
            return franjaA.SeSolapaCon(franjaB);
        }

        private static void RegistrarSolapePar(
            Dictionary<(int IdMenor, int IdMayor), SolapePar> solapesPorPar,
            SesionAnalizable itemA,
            SesionAnalizable itemB,
            DateTime fecha,
            TipoSolapeSesion tipo)
        {
            int idA = itemA.Sesion.IdSesion;
            int idB = itemB.Sesion.IdSesion;
            var clavePar = idA < idB ? (idA, idB) : (idB, idA);

            if (solapesPorPar.TryGetValue(clavePar, out var existente))
            {
                existente.Tipo |= tipo;
                return;
            }

            solapesPorPar[clavePar] = new SolapePar
            {
                ItemA = idA < idB ? itemA : itemB,
                ItemB = idA < idB ? itemB : itemA,
                Fecha = fecha,
                Tipo = tipo
            };
        }

        /// <summary>
        /// Construye la clave normalizada de cohorte exigiendo <c>IdPeriodo &gt; 0</c>, <c>IdSede &gt; 0</c>,
        /// <c>IdPrograma &gt; 0</c> y <c>Semestre</c> no vacío, excluyendo modalidad y subunidad
        /// (A1, Fases 2674, 2678, 2682, 2690, 2694, 2698, 2701). Retorna <c>null</c> si falta alguna dimensión.
        /// </summary>
        private static string ConstruirClaveCohorte(SesionListItem sesion)
        {
            string semestre = NormalizarClave(sesion.Semestre);

            // Identidad estricta de cohorte en las 4 dimensiones: periodo, sede, programa y semestre (Fase 2701).
            if (string.IsNullOrEmpty(semestre)
                || sesion.IdPeriodo <= 0
                || sesion.IdSede <= 0
                || sesion.IdPrograma <= 0)
            {
                return null;
            }

            string sedeKey = sesion.IdSede.ToString(CultureInfo.InvariantCulture);
            string programaKey = sesion.IdPrograma.ToString(CultureInfo.InvariantCulture);

            return string.Concat(
                sesion.IdPeriodo.ToString(CultureInfo.InvariantCulture), "|",
                sedeKey, "|",
                programaKey, "|",
                semestre);
        }

        /// <summary>
        /// Devuelve la clave invariante del salón físico (<c>"AULA:{IdAula}"</c>) o cadena vacía sin aula física (Fases 2671 y 2684).
        /// </summary>
        private static string ConstruirClaveSalon(SesionListItem sesion)
        {
            return sesion.IdAula > 0
                ? string.Concat("AULA:", sesion.IdAula.ToString(CultureInfo.InvariantCulture))
                : string.Empty;
        }

        /// <summary>
        /// Determina si dos sesiones corresponden a la misma asignatura priorizando <c>IdAsignatura</c>,
        /// luego <c>AsignaturaCodMateria</c> (proyectado en ambas vistas) y finalmente <c>AsignaturaNombre</c> (Fase 2699).
        /// </summary>
        private static bool EsMismaAsignatura(SesionListItem a, SesionListItem b)
        {
            if (a.IdAsignatura > 0 && b.IdAsignatura > 0)
            {
                return a.IdAsignatura == b.IdAsignatura;
            }

            string codA = NormalizarClave(a.AsignaturaCodMateria);
            string codB = NormalizarClave(b.AsignaturaCodMateria);
            if (!string.IsNullOrEmpty(codA) && !string.IsNullOrEmpty(codB))
            {
                return string.Equals(codA, codB, StringComparison.Ordinal);
            }

            return string.Equals(
                NormalizarClave(a.AsignaturaNombre),
                NormalizarClave(b.AsignaturaNombre),
                StringComparison.Ordinal);
        }

        private static SolapeSesionInfo CrearDetalleContraparte(
            SesionListItem contraparte,
            string claveSalonContraparte,
            TipoSolapeSesion tipo,
            DateTime fecha)
        {
            string programaContraparte = !string.IsNullOrWhiteSpace(contraparte.ProgramaAbreviatura)
                ? contraparte.ProgramaAbreviatura
                : (contraparte.ProgramaNombre ?? string.Empty);

            return new SolapeSesionInfo
            {
                IdSesionContraparte = contraparte.IdSesion,
                Tipo = tipo,
                Fecha = fecha,
                HorarioContraparte = contraparte.HorarioSesion ?? string.Empty,
                AsignaturaContraparte = contraparte.AsignaturaNombre ?? string.Empty,
                SemestreContraparte = contraparte.Semestre ?? string.Empty,
                SedeContraparte = contraparte.SedeCiudad ?? string.Empty,
                IdSedeContraparte = contraparte.IdSede,
                ProgramaContraparte = programaContraparte,
                DocenteContraparte = contraparte.DocenteNombre ?? string.Empty,
                SalonContraparte = claveSalonContraparte
            };
        }

        /// <summary>
        /// Normalización canónica única de claves textuales compartida entre el analizador y la UI (Fase 2704).
        /// </summary>
        internal static string NormalizarClave(string valor)
        {
            return string.IsNullOrWhiteSpace(valor) ? string.Empty : valor.Trim().ToUpperInvariant();
        }
    }
}
