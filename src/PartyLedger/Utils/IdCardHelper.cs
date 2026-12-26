using System;
using System.Text.RegularExpressions;

namespace PartyLedger.Utils
{
    public static class IdCardHelper
    {
        public static string Normalize(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return "";
            return Regex.Replace(input, @"\s+", "").ToUpperInvariant();
        }

        public static string Mask(string id)
        {
            if (string.IsNullOrEmpty(id)) return "";
            if (id.Length < 9) return new string('*', id.Length);
            return id.Substring(0, 4) + new string('*', id.Length - 8) + id.Substring(id.Length - 4, 4);
        }

        public static bool LengthLooksNormal(string normalized)
        {
            return !string.IsNullOrEmpty(normalized) && normalized.Length >= 15 && normalized.Length <= 20;
        }
    }
}
