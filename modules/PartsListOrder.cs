using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace SemanticDrawings
{
    public static class PartsListOrder
    {
        public static IEnumerable<string[]> ByPosition(IEnumerable<string[]> rows)
        {
            return rows.OrderBy(row =>
            {
                int position;
                return int.TryParse(row[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out position) ? position : int.MaxValue;
            }).ThenBy(row => row[1], System.StringComparer.OrdinalIgnoreCase);
        }
    }
}
