using PartyLedger.Utils;

namespace PartyLedger.Models
{
    public class DuesRecord
    {
        public long Id { get; set; }
        public long MemberId { get; set; }
        public string YearMonth { get; set; }
        public decimal? Amount { get; set; }
        public bool IsPaid { get; set; }
        public bool IsSlash { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }
        public string MemberName { get; set; }

        public DuesState State
        {
            get
            {
                if (IsSlash) return DuesState.Slash;
                if (IsPaid) return DuesState.Paid;
                return DuesState.Unpaid;
            }
        }
        public string StateText { get { return EnumText.DuesStateText(State); } }
        public string AmountDisplay
        {
            get
            {
                if (IsSlash) return "/";
                return Amount.HasValue ? MoneyHelper.FormatDues(Amount.Value) : "";
            }
        }
    }

    public class AttendanceExemption
    {
        public long Id { get; set; }
        public long MemberId { get; set; }
        public string StartMonth { get; set; }
        public string EndMonth { get; set; }
        public string Reason { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }

        public bool IsMonthCovered(string ym)
        {
            if (string.IsNullOrEmpty(StartMonth)) return false;
            return string.CompareOrdinal(StartMonth, ym) <= 0 &&
                   (string.IsNullOrEmpty(EndMonth) || string.CompareOrdinal(ym, EndMonth) <= 0);
        }
    }
}
