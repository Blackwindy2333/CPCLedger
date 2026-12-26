using System.IO;
using System.Linq;

namespace PartyLedger.Utils
{
    public static class MaskHelper
    {
        public static string SafeFileName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return "未命名";
            string cleaned = new string(name.Trim().Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c).ToArray());
            return cleaned.Length == 0 ? "未命名" : cleaned;
        }
    }
}
