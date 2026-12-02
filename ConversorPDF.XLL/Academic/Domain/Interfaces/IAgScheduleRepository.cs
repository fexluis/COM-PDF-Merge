using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using ConversorPDF.XLL.Academic.Application.DTOs;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using CSharpFunctionalExtensions;

namespace ConversorPDF.XLL.Academic.Domain.Interfaces
{
    /// <summary>
    /// Repositorio para la gestión de persistencia de las tablas del AG (aulas, bloques, corridas, individuos, genes, staging).
    /// </summary>
    public interface IAgScheduleRepository
    {
        Task<Result<IReadOnlyCollection<AgAula>>> GetAulasAsync(string subunidad, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgAula>>> GetAulasPorPeriodoAsync(int idPeriodo, int? idSede, int? idPrograma, string semestre, string grupo, string subunidad, CancellationToken ct);
        Task<Result<AgAula>> GetAulaByIdAsync(long idAula, CancellationToken ct);
        Task<Result<long>> InsertAulaAsync(AgAula aula, CancellationToken ct);
        Task<Result<long>> InsertAulaConAsignaturasAsync(AgAula aula, CancellationToken ct);
        /// <summary>Materializa o actualiza de forma idempotente un aula en <c>ag_aula</c> por <c>(aula_ref, subunidad)</c> (Fase 2734).</summary>
        Task<Result<int>> EnsureAulaByRefAsync(AgAula aula, CancellationToken ct);
        /// <summary>
        /// Materializa o actualiza de forma idempotente un aula en <c>ag_aula</c> por <c>(aula_ref, subunidad)</c>.
        /// En aulas nuevas valida elegibilidad y asocia sus asignaturas en <c>ag_aula_asignatura</c> atómicamente;
        /// en aulas ya existentes actualiza solo dimensiones sin alterar relaciones (Fases 2762 y 2771).
        /// </summary>
        Task<Result<int>> EnsureAulaConAsignaturasAsync(AgAula aula, CancellationToken ct);
        Task<Result> InsertAulaAsignaturasAsync(long idAula, IEnumerable<int> idAsignaturas, CancellationToken ct);
        Task<Result> NormalizarPatronAulaAsignaturaAsync(long idAula, int idAsignatura, AgModoPatronUnDia modo, CancellationToken ct);
        Task<Result> NormalizarPatronesAulaAsignaturaBatchAsync(IReadOnlyCollection<(long IdAula, int IdAsignatura, string NuevoPatron)> actualizaciones, CancellationToken ct);
        Task<Result> DesactivarRelacionesAulaAsignaturaAsync(IReadOnlyCollection<(long IdAula, int IdAsignatura)> relaciones, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgBloqueHorario>>> GetBloquesHorariosAsync(string subunidad, CancellationToken ct);
        Task<Result<long>> InsertCorridaAsync(AgCorrida corrida, CancellationToken ct);
        Task<Result> UpdateCorridaAsync(AgCorrida corrida, CancellationToken ct);
        Task<Result<AgCorrida>> GetCorridaByIdAsync(long idCorrida, CancellationToken ct);
        Task<Result<CuadreCorrida>> GetCuadreCorridaAsync(long idCorrida, CancellationToken ct);
        Task<Result<AgCorrida>> GetUltimaCorridaAsync(int idPeriodo, int idPrograma, string subunidad, CancellationToken ct);
        Task<Result<long>> SaveIndividuoAsync(AgIndividuo individuo, CancellationToken ct);
        Task<Result<AgIndividuo>> GetIndividuoByIdAsync(long idIndividuo, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgViolacion>>> GetViolacionesByIndividuoAsync(long idIndividuo, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgGen>>> GetGenesByIndividuoAsync(long idIndividuo, CancellationToken ct);
        Task<Result<AgCorridaHuerfana>> DetectarCorridaHuerfanaAsync(long idCorrida, CancellationToken ct);
        Task<Result> ReinsertarCabeceraHuerfanaAsync(AgCorrida corrida, long idCorrida, AgIndividuo individuo, CancellationToken ct);

        Task<Result> ReemplazarViolacionesAsync(long idIndividuo, IReadOnlyCollection<AgViolacion> violaciones, int hardViolations, double softViolations, AgEstadoIndividuo estado, long idCorrida, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgIndividuo>>> GetIndividuosByCorridaAsync(long idCorrida, CancellationToken ct);
        Task<Result> SaveBitacoraAsync(AgBitacora bitacora, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgBitacora>>> GetBitacorasByCorridaAsync(long idCorrida, CancellationToken ct);
        Task<Result> GuardarStagingAsync(long idCorrida, long idIndividuo, IEnumerable<AgVinculacion> vinculaciones, IEnumerable<AgSesion> sesiones, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgVinculacion>>> GetVinculacionesStagingAsync(long idCorrida, CancellationToken ct);
        Task<Result<IReadOnlyCollection<AgSesion>>> GetSesionesStagingAsync(long idCorrida, CancellationToken ct);
        Task<Result> LimpiarStagingAsync(long idCorrida, CancellationToken ct);
        Task<Result> LimpiarStagingAsync(int idPeriodo, int idPrograma, CancellationToken ct);
    }
}
