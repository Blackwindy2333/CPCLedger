using System;

namespace PartyLedger.Models
{
    public class Member
    {
        public long Id { get; set; }
        public string Name { get; set; }
        public string IdCard { get; set; }
        public string Phone { get; set; }
        public string WorkUnit { get; set; }
        public string AdminDuty { get; set; }
        public string WorkUnitAddress { get; set; }
        public DateTime? JoinDate { get; set; }
        public DateTime? JoinBranchDate { get; set; }
        public DateTime? LeaveBranchDate { get; set; }
        public string Remark { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }
        public bool IsOnRoster { get { return !LeaveBranchDate.HasValue; } }
        public DuesState? CurrentMonthDuesStatus { get; set; }

        public Member()
        {
            Name = ""; IdCard = ""; Phone = ""; WorkUnit = ""; AdminDuty = "";
            WorkUnitAddress = ""; Remark = "";
        }
    }
}
