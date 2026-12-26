using System;
using System.Collections.Generic;
using System.Data.SQLite;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Data
{
    /// <summary>活动参会人员子表只读仓储（写入统一由 ActivityRepo.Insert / UpdateWithChildren 负责）。</summary>
    public class ActivityAttendeeRepo
    {
        internal const string SelectCols =
            "Id, ActivityId, MemberId, MemberName, ShouldAttend, IsPresent, AbsenceReason, SortOrder, CreatedAt";

        private readonly DbContext _db;

        public ActivityAttendeeRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        /// <summary>某活动的全部参会行，按 SortOrder, Id 升序。</summary>
        public List<ActivityAttendee> GetByActivity(long activityId)
        {
            var list = new List<ActivityAttendee>();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM ActivityAttendee WHERE ActivityId=@activityId ORDER BY SortOrder ASC, Id ASC;", conn))
            {
                cmd.Param("@activityId", activityId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(Map(rd));
                }
            }
            return list;
        }

        internal static ActivityAttendee Map(SQLiteDataReader rd)
        {
            var a = new ActivityAttendee();
            a.Id = RepoHelper.GetLong(rd, "Id");
            a.ActivityId = RepoHelper.GetLong(rd, "ActivityId");
            a.MemberId = RepoHelper.GetLongN(rd, "MemberId");
            a.MemberName = RepoHelper.GetStrNonNull(rd, "MemberName");
            a.ShouldAttend = RepoHelper.GetBool(rd, "ShouldAttend");
            a.IsPresent = RepoHelper.GetBool(rd, "IsPresent");
            a.AbsenceReason = RepoHelper.GetStrNonNull(rd, "AbsenceReason");
            a.SortOrder = RepoHelper.GetInt(rd, "SortOrder");
            a.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            return a;
        }
    }
}
