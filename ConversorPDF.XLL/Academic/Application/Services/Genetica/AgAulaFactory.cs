using System;
using ConversorPDF.XLL.Academic.Application.DTOs;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;

namespace ConversorPDF.XLL.Academic.Application.Services.Genetica
{
    /// <summary>
    /// Fábrica para materializar entidades AgAula a partir de AgContextoSeleccionDto.
    /// Garantiza que AulaRef contenga la Modalidad (evitando colisión de tuplas S) y que los campos canónicos queden sincronizados.
    /// </summary>
    public static class AgAulaFactory
    {
        /// <summary>
        /// Generador canónico de la clave natural AulaRef (idperiodo|idsede|idprograma|semestre|grupo|modalidad).
        /// Normaliza la modalidad al código canónico antes de convertir a mayúsculas invariantes (Fases 237 y 786).
        /// </summary>
        public static string ConstruirAulaRef(int idPeriodo, int idSede, int idPrograma, string semestre, string grupo, string modalidad)
        {
            string modNormalizada = ModalidadTutoriaCatalog.NormalizarTutoria(modalidad);
            return $"{idPeriodo}|{idSede}|{idPrograma}|{(semestre ?? "").Trim().ToUpperInvariant()}|{(grupo ?? "").Trim().ToUpperInvariant()}|{modNormalizada.Trim().ToUpperInvariant()}";
        }

        /// <summary>
        /// Extrae la clave de cohorte lógica (idperiodo|idsede|semestre|grupo|modalidad) omitiendo idprograma para permitir match con homónimos (Fase 645).
        /// </summary>
        public static string ExtraerCohorte(string aulaRef)
        {
            if (string.IsNullOrWhiteSpace(aulaRef)) return string.Empty;
            var p = aulaRef.Split('|');
            if (p.Length < 6) return string.Empty;
            return (p[0] + "|" + p[1] + "|" + p[3] + "|" + p[4] + "|" + p[5]).ToUpperInvariant();
        }

        public static AgAula CrearDesdeDto(AgContextoSeleccionDto dto, VentanaSemestre ventana = null, string subunidad = "")
        {
            if (dto == null) throw new ArgumentNullException(nameof(dto));

            string mod = ModalidadTutoriaCatalog.NormalizarTutoria(dto.Modalidad);
            int esVirtual = (dto.EsVirtual > 0 || ModalidadTutoriaCatalog.EsPlataforma(mod)) ? 1 : 0;
            string modVinculacion = esVirtual == 1 ? ModalidadTutoriaCatalog.Plataforma : mod;
            string grupo = string.IsNullOrWhiteSpace(dto.Grupo) ? "A" : dto.Grupo.Trim().ToUpperInvariant();
            string sem = string.IsNullOrWhiteSpace(dto.Semestre) ? "I" : dto.Semestre.Trim().ToUpperInvariant();

            int capacidad = dto.Capacidad > 0 ? dto.Capacidad : (esVirtual == 1 ? 999 : 30);
            string tipoAula = !string.IsNullOrWhiteSpace(dto.TipoAula) 
                ? dto.TipoAula 
                : (esVirtual == 1 ? "VIRTUAL" : "ESTANDAR");
            string caracteristicasJson = !string.IsNullOrWhiteSpace(dto.CaracteristicasJson) ? dto.CaracteristicasJson : "{}";

            // Fase 237: Recomputar AulaRef después de forzar modalidad para sincronía total con la tupla S
            string aulaRefCalculada = ConstruirAulaRef(dto.IdPeriodo, dto.IdSede, dto.IdPrograma, sem, grupo, modVinculacion);
            string codigo = !string.IsNullOrWhiteSpace(dto.Codigo) ? dto.Codigo : aulaRefCalculada;
            string nombre = !string.IsNullOrWhiteSpace(dto.Nombre) ? dto.Nombre : aulaRefCalculada;

            return new AgAula
            {
                Id = 0,
                IdSede = dto.IdSede,
                IdPeriodo = dto.IdPeriodo,
                IdPrograma = dto.IdPrograma,
                Codigo = codigo ?? string.Empty,
                Nombre = nombre ?? string.Empty,
                Capacidad = capacidad,
                TipoAula = tipoAula ?? "ESTANDAR",
                EsVirtual = esVirtual,
                Estado = AgEstadoAula.Disponible,
                CaracteristicasJson = caracteristicasJson ?? "{}",
                Semestre = sem,
                Grupo = grupo,
                ModalidadVinculacion = modVinculacion,
                FechaInicio = ventana != null ? ventana.FechaInicio.ToString("yyyy-MM-dd") : string.Empty,
                FechaFin = ventana != null ? ventana.FechaFin.ToString("yyyy-MM-dd") : string.Empty,
                SemestreInicio = ventana != null ? ventana.FechaInicio.ToString("yyyy-MM-dd") : string.Empty,
                SemestreFin = ventana != null ? ventana.FechaFin.ToString("yyyy-MM-dd") : string.Empty,
                VentanaOrigen = ventana != null ? ventana.Origen.ToString() : string.Empty,
                AulaRef = aulaRefCalculada,
                Subunidad = subunidad ?? string.Empty,
                Jornada = dto.Jornada ?? string.Empty,
                HorasDia = dto.HorasDia,
                DiasVentana = dto.DiasVentana ?? string.Empty
            };
        }

        /// <summary>
        /// Materializa de forma determinista una entidad <see cref="AgAula"/> a partir de los 6 nodos
        /// jerárquicos del árbol académico (<c>k1</c>=Período, <c>k2</c>=Sede, <c>k3</c>=Programa,
        /// <c>k4</c>=Semestre, <c>k5</c>=Grupo, <c>k6</c>=Modalidad) y la subunidad propia de la sede del nodo (Fase 2735).
        /// </summary>
        /// <param name="k1">Nodo Nivel 1 (Período).</param>
        /// <param name="k2">Nodo Nivel 2 (Sede).</param>
        /// <param name="k3">Nodo Nivel 3 (Programa).</param>
        /// <param name="k4">Nodo Nivel 4 (Semestre).</param>
        /// <param name="k5">Nodo Nivel 5 (Grupo).</param>
        /// <param name="k6">Nodo Nivel 6 (Modalidad y dimensiones seleccionadas).</param>
        /// <param name="subunidadSede">Subunidad propia de la sede del nodo (no ambiental).</param>
        public static AgAula DesdeNodosArbol(
            AgNodoArbolKey k1,
            AgNodoArbolKey k2,
            AgNodoArbolKey k3,
            AgNodoArbolKey k4,
            AgNodoArbolKey k5,
            AgNodoArbolKey k6,
            string subunidadSede = "")
        {
            if (k1 == null) throw new ArgumentNullException(nameof(k1));
            if (k2 == null) throw new ArgumentNullException(nameof(k2));
            if (k3 == null) throw new ArgumentNullException(nameof(k3));
            if (k4 == null) throw new ArgumentNullException(nameof(k4));
            if (k5 == null) throw new ArgumentNullException(nameof(k5));
            if (k6 == null) throw new ArgumentNullException(nameof(k6));

            string mod = ModalidadTutoriaCatalog.NormalizarTutoria(k6.Codigo);
            int esVirtual = ModalidadTutoriaCatalog.EsPlataforma(mod) ? 1 : 0;
            string modVinculacion = esVirtual == 1 ? ModalidadTutoriaCatalog.Plataforma : mod;
            string sem = string.IsNullOrWhiteSpace(k4.Codigo) ? "I" : k4.Codigo.Trim().ToUpperInvariant();
            string grupo = string.IsNullOrWhiteSpace(k5.Codigo) ? "A" : k5.Codigo.Trim().ToUpperInvariant();
            string aulaRef = ConstruirAulaRef(k1.Id, k2.Id, k3.Id, sem, grupo, modVinculacion);

            return new AgAula
            {
                Id = 0,
                IdPeriodo = k1.Id,
                IdSede = k2.Id,
                IdPrograma = k3.Id,
                Codigo = aulaRef,
                Nombre = aulaRef,
                Capacidad = 0,
                TipoAula = "ESTANDAR",
                EsVirtual = esVirtual,
                Estado = AgEstadoAula.Disponible,
                CaracteristicasJson = "{}",
                Semestre = sem,
                Grupo = grupo,
                ModalidadVinculacion = modVinculacion,
                FechaInicio = string.Empty,
                FechaFin = string.Empty,
                SemestreInicio = string.Empty,
                SemestreFin = string.Empty,
                VentanaOrigen = string.Empty,
                AulaRef = aulaRef,
                Subunidad = AgSubunidadKey.NormalizarSubunidad(subunidadSede),
                Jornada = (k6.Jornada ?? string.Empty).Trim(),
                HorasDia = k6.HorasDia,
                DiasVentana = (k6.DiasVentana ?? string.Empty).Trim()
            };
        }
    }
}
