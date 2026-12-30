using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace AiOffice.Core.Excel
{
    public static class ExcelValidationRules
    {
        public static bool ListAccepts(IEnumerable<object?> options, object? value, bool ignoreBlank)
        {
            var text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
            if (text.Length == 0 && ignoreBlank) return true;
            return options.Any(option => string.Equals(Convert.ToString(option, CultureInfo.InvariantCulture),
                text, StringComparison.OrdinalIgnoreCase));
        }
    }
}
