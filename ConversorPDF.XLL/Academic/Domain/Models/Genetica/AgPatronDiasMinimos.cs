using System;
using System.Collections.Generic;
using System.Linq;

namespace ConversorPDF.XLL.Academic.Domain.Models.Genetica
{
    /// <summary>
    /// Política de dominio para garantizar un patrón mínimo de 2 días en entrada y catálogo semanal (Fase 2573).
    /// Evita asignaturas con un único día efectivo en cualquier ventana (3, 5 o 7 días).
    /// </summary>
    public static class AgPatronDiasMinimos
    {
        public const int MinimoDias = 2;

        /// <summary>
        /// Evalúa si el conjunto de días es insuficiente (menor a 2 días distintos o nulo).
        /// </summary>
        /// <param name="dias">Colección de días evaluados.</param>
        /// <returns>True si es nulo o contiene menos de MinimoDias días distintos.</returns>
        public static bool EsInsuficiente(IReadOnlyList<int> dias)
            => dias == null || dias.Distinct().Count() < MinimoDias;

        /// <summary>
        /// Intenta completar determinísticamente un segundo día dentro de la ventana dada (Fase 2591).
        /// Retorna false si la ventana es nula o tiene menos de MinimoDias (2 días).
        /// </summary>
        public static bool TryCompletar(
            int dia,
            IReadOnlyList<int> ventana,
            out IReadOnlyList<int> completos)
        {
            completos = null;
            if (ventana == null || ventana.Count < MinimoDias)
                return false;

            // Fase 2581: Garantizar que el resultado pertenezca 100% a la ventana del aula
            if (!ventana.Contains(dia))
            {
                completos = ventana
                    .OrderBy(d => Math.Abs(d - dia))
                    .ThenBy(d => d)
                    .Take(MinimoDias)
                    .OrderBy(d => d)
                    .ToList();
                return completos.Count >= MinimoDias;
            }

            var candidatos = ventana.Where(d => d != dia).ToList();
            if (candidatos.Count == 0)
                return false;

            var segundo = candidatos
                .OrderBy(d => Math.Abs(d - dia))
                .ThenBy(d => d)
                .First();

            completos = new[] { dia, segundo }
                .Distinct()
                .OrderBy(d => d)
                .ToList();

            return completos.Count >= MinimoDias;
        }

        /// <summary>
        /// Completa un segundo día determinista para un día base dentro de la ventana dada.
        /// Selecciona el día de menor distancia absoluta; en caso de empate, el menor día.
        /// Si la ventana tiene menos de 2 días, retorna el día original sin lanzar excepción (Fase 2594).
        /// </summary>
        /// <param name="dia">Día único presente.</param>
        /// <param name="ventana">Ventana de días disponibles del aula.</param>
        /// <returns>Colección de 2 días ordenados ascendentemente, o el día original si la ventana es insuficiente.</returns>
        public static IReadOnlyList<int> Completar(
            int dia,
            IReadOnlyList<int> ventana)
        {
            if (TryCompletar(dia, ventana, out var res))
                return res;

            return new[] { dia };
        }

        /// <summary>
        /// Normaliza una lista de días contra la ventana permitida.
        /// Si resulta insuficiente y se solicita completar, completa a 2 días usando la ventana.
        /// </summary>
        /// <param name="dias">Días de entrada.</param>
        /// <param name="ventana">Días de la ventana del aula.</param>
        /// <param name="completar">Indica si se debe expandir a mínimo 2 días si es insuficiente.</param>
        /// <returns>Lista normalizada de días efectivos.</returns>
        public static IReadOnlyList<int> Normalizar(
            IReadOnlyList<int> dias,
            IReadOnlyList<int> ventana,
            bool completar)
        {
            if (dias == null)
                return new List<int>();

            var ventanaSegura = ventana ?? new List<int>();
            var efectivos = dias
                .Where(d => ventanaSegura.Count == 0 || ventanaSegura.Contains(d))
                .Distinct()
                .OrderBy(d => d)
                .ToList();

            if (!EsInsuficiente(efectivos))
                return efectivos;

            if (!completar || ventanaSegura.Count < MinimoDias)
                return efectivos;

            int diaBase = efectivos.Count > 0 ? efectivos[0] : ventanaSegura[0];
            return TryCompletar(diaBase, ventanaSegura, out var res) ? res : efectivos;
        }
    }
}
