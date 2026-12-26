using System;
using System.Collections.Generic;
using System.Linq;

namespace PartyLedger.Models
{
    public class ActivityTypeDict
    {
        public string TypeCode { get; set; }
        public string TypeName { get; set; }
        public bool DefaultCountAsOrgLife { get; set; }
        public bool IsBuiltin { get; set; }
        public bool IsActive { get; set; }
        public int SortOrder { get; set; }
        public string Remark { get; set; }
    }

    public class Activity
    {
        public long Id { get; set; }
        public string TypeCode { get; set; }
        public string TypeName { get; set; }
        public string Title { get; set; }
        public string Status { get; set; }
        public bool IsExpanded { get; set; }
        public string GroupName { get; set; }
        public DateTime StartTime { get; set; }
        public DateTime? EndTime { get; set; }
        public string Location { get; set; }
        public string HostName { get; set; }
        public string RecorderName { get; set; }
        public string TeacherName { get; set; }
        public string LectureForm { get; set; }
        public string GuestsText { get; set; }
        public string ExpectedAdjustNote { get; set; }
        public bool CountAsOrgLife { get; set; }
        public string Topics { get; set; }
        public string Content { get; set; }
        public string Decision { get; set; }
        public string DutyAndDeadline { get; set; }
        public string ImplementationNote { get; set; }
        public string Remark { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }
        public List<ActivityAttendee> Attendees { get; set; }
        public List<DemocraticReview> Reviews { get; set; }

        public Activity()
        {
            Status = ActivityStatus.Plan; CountAsOrgLife = true;
            TypeCode = ""; TypeName = ""; Title = ""; GroupName = ""; Location = "";
            HostName = ""; RecorderName = ""; TeacherName = ""; LectureForm = "";
            GuestsText = ""; ExpectedAdjustNote = ""; Topics = ""; Content = "";
            Decision = ""; DutyAndDeadline = ""; ImplementationNote = ""; Remark = "";
            Attendees = new List<ActivityAttendee>(); Reviews = new List<DemocraticReview>();
        }
        public int ExpectedCount { get { return Attendees.Count(a => a.MemberId.HasValue && a.ShouldAttend); } }
        public int ActualCount { get { return Attendees.Count(a => a.MemberId.HasValue && a.IsPresent); } }
        public int AbsentCount { get { return Attendees.Count(a => a.MemberId.HasValue && a.ShouldAttend && !a.IsPresent); } }
        public string PresentNamesText { get { return string.Join("、", Attendees.Where(a => a.MemberId.HasValue && a.IsPresent).Select(a => a.MemberName)); } }
        public string AbsentText
        {
            get
            {
                var xs = Attendees.Where(a => a.ShouldAttend && !a.IsPresent).Select(a => a.MemberName + "（" + (a.AbsenceReason ?? "") + "）").ToList();
                return xs.Count == 0 ? "无" : string.Join("、", xs);
            }
        }
        public string ExpandedText { get { return IsExpanded ? "是" : "否"; } }
        public string StatusText { get { return EnumText.ActivityStatusText(Status); } }
    }

    public class ActivityAttendee
    {
        public long Id { get; set; }
        public long ActivityId { get; set; }
        public long? MemberId { get; set; }
        public string MemberName { get; set; }
        public bool ShouldAttend { get; set; }
        public bool IsPresent { get; set; }
        public string AbsenceReason { get; set; }
        public int SortOrder { get; set; }
        public string CreatedAt { get; set; }
        public ActivityAttendee() { MemberName = ""; AbsenceReason = ""; ShouldAttend = true; IsPresent = true; }
        public string DisplayState { get { return !ShouldAttend ? "不计应到" : (IsPresent ? "出席" : "缺席"); } }
    }

    public class DemocraticReview
    {
        public long Id { get; set; }
        public long ActivityId { get; set; }
        public long MemberId { get; set; }
        public int? ExcellentVotes { get; set; }
        public int? QualifiedVotes { get; set; }
        public int? BasicQualifiedVotes { get; set; }
        public int? UnqualifiedVotes { get; set; }
        public string Grade { get; set; }
        public string Opinion { get; set; }
        public string Remark { get; set; }
        public string CreatedAt { get; set; }
        public string UpdatedAt { get; set; }
        public string MemberName { get; set; }
        public string ActivityTitle { get; set; }
        public DateTime? ActivityStartTime { get; set; }
        public string VotesText
        {
            get
            {
                if (!ExcellentVotes.HasValue || !QualifiedVotes.HasValue || !BasicQualifiedVotes.HasValue || !UnqualifiedVotes.HasValue) return "";
                return string.Format("优{0}/合{1}/基{2}/不{3}", ExcellentVotes, QualifiedVotes, BasicQualifiedVotes, UnqualifiedVotes);
            }
        }
        public DemocraticReview() { Grade = ""; Opinion = ""; Remark = ""; }
    }
}
