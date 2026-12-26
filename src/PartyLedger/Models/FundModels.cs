using System;
using PartyLedger.Utils;

namespace PartyLedger.Models
{
    public class FundCategory
    {
        public long Id { get; set; }
        public string FundType { get; set; }
        public string Name { get; set; }
        public string Direction { get; set; }
        public int SortOrder { get; set; }
        public bool IsBuiltin { get; set; }
        public bool IsActive { get; set; }
        public string Remark { get; set; }
        public int UsedCount { get; set; }
        public string DirectionText { get { return EnumText.DirectionText(Direction); } }
        public FundCategory() { FundType = ""; Name = ""; Direction = ""; Remark = ""; IsActive = true; }
    }

    public class FundTransaction
    {
        public long Id { get; set; }
        public string FundType { get; set; }
        public DateTime BizDate { get; set; }
        public string Direction { get; set; }
        public long CategoryId { get; set; }
        public string CategoryNameSnapshot { get; set; }
        public string Summary { get; set; }
        public decimal Amount { get; set; }
        public string VoucherNo { get; set; }
        public string HandlerName { get; set; }
        public string ApproverName { get; set; }
        public string PayMethod { get; set; }
        public int VoucherCount { get; set; }
        public long? ActivityId { get; set; }
        public string Remark { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }
        public string CategoryName { get; set; }
        public string ActivityTitle { get; set; }
        public decimal SignedAmount { get { return Direction == FundDirections.In ? Amount : -Amount; } }
        public string DirectionText { get { return EnumText.DirectionText(Direction); } }
        public FundTransaction()
        {
            FundType = ""; Direction = ""; CategoryNameSnapshot = ""; Summary = "";
            VoucherNo = ""; HandlerName = ""; ApproverName = ""; PayMethod = "银行转账"; Remark = "";
        }
    }
}
