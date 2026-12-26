using System;
using System.Collections.Generic;
using System.Data.SQLite;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Data
{
    /// <summary>民主评议明细只读仓储（写入统一由 ActivityRepo.Insert / UpdateWithChildren 负责）。</summary>
    public class DemocraticReviewRepo
    {
        internal const string SelectCols =
            "r.Id, r.ActivityId, r.MemberId, r.ExcellentVotes, r.QualifiedVotes, r.BasicQualifiedVotes, r.UnqualifiedVotes, " +
            "r.Grade, r.Opinion, r.Remark, r.CreatedAt, r.UpdatedAt, " +
            "COALESCE(m.Name, '') AS MemberName, COALESCE(a.Title, '') AS ActivityTitle, a.StartTime AS ActivityStartTime";

        internal const string FromJoins =
            " FROM DemocraticReview r LEFT JOIN Member m ON m.Id = r.MemberId LEFT JOIN Activity a ON a.Id = r.ActivityId ";

        private readonly DbContext _db;

        public DemocraticReviewRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        /// <summary>某党员的全部民主评议记录（JOIN Activity 填 ActivityTitle / ActivityStartTime，按活动时间倒序）。</summary>
        public List<DemocraticReview> GetByMember(long memberId)
        {
            var list = new List<DemocraticReview>();
            string sql = "SELECT " + SelectCols + FromJoins +
                         "WHERE r.MemberId=@memberId ORDER BY a.StartTime DESC, r.Id DESC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                cmd.Param("@memberId", memberId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(Map(rd));
                }
            }
            return list;
        }

        /// <summary>某活动的全部民主评议记录（按 Id 升序）。</summary>
        public List<DemocraticReview> GetByActivity(long activityId)
        {
            var list = new List<DemocraticReview>();
            string sql = "SELECT " + SelectCols + FromJoins +
                         "WHERE r.ActivityId=@activityId ORDER BY r.Id ASC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                cmd.Param("@activityId", activityId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(Map(rd));
                }
            }
            return list;
        }

        internal static DemocraticReview Map(SQLiteDataReader rd)
        {
            var r = new DemocraticReview();
            r.Id = RepoHelper.GetLong(rd, "Id");
            r.ActivityId = RepoHelper.GetLong(rd, "ActivityId");
            r.MemberId = RepoHelper.GetLong(rd, "MemberId");
            r.ExcellentVotes = RepoHelper.GetIntN(rd, "ExcellentVotes");
            r.QualifiedVotes = RepoHelper.GetIntN(rd, "QualifiedVotes");
            r.BasicQualifiedVotes = RepoHelper.GetIntN(rd, "BasicQualifiedVotes");
            r.UnqualifiedVotes = RepoHelper.GetIntN(rd, "UnqualifiedVotes");
            r.Grade = RepoHelper.GetStrNonNull(rd, "Grade");
            r.Opinion = RepoHelper.GetStrNonNull(rd, "Opinion");
            r.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            r.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            r.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            r.MemberName = RepoHelper.GetStrNonNull(rd, "MemberName");
            r.ActivityTitle = RepoHelper.GetStrNonNull(rd, "ActivityTitle");
            r.ActivityStartTime = RepoHelper.GetMinN(rd, "ActivityStartTime");
            return r;
        }
    }
}
