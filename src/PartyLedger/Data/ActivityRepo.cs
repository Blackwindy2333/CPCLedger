using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Data
{
    /// <summary>学习会议 / 活动台账仓储（主表 Activity + 参会子表 + 民主评议子表）。</summary>
    public class ActivityRepo
    {
        private const string SelectCols =
            "a.Id, a.TypeCode, a.TypeName, a.Title, a.Status, a.IsExpanded, a.GroupName, a.StartTime, a.EndTime, " +
            "a.Location, a.HostName, a.RecorderName, a.TeacherName, a.LectureForm, a.GuestsText, a.ExpectedAdjustNote, " +
            "a.CountAsOrgLife, a.Topics, a.Content, a.Decision, a.DutyAndDeadline, a.ImplementationNote, a.Remark, a.CreatedAt, a.UpdatedAt";

        private const string InsertActivitySql =
            "INSERT INTO Activity(TypeCode, TypeName, Title, Status, IsExpanded, GroupName, StartTime, EndTime, Location, HostName, " +
            "RecorderName, TeacherName, LectureForm, GuestsText, ExpectedAdjustNote, CountAsOrgLife, Topics, Content, Decision, " +
            "DutyAndDeadline, ImplementationNote, Remark, CreatedAt, UpdatedAt) VALUES(" +
            "@TypeCode, @TypeName, @Title, @Status, @IsExpanded, @GroupName, @StartTime, @EndTime, @Location, @HostName, " +
            "@RecorderName, @TeacherName, @LectureForm, @GuestsText, @ExpectedAdjustNote, @CountAsOrgLife, @Topics, @Content, @Decision, " +
            "@DutyAndDeadline, @ImplementationNote, @Remark, @CreatedAt, @UpdatedAt);";

        private const string UpdateActivitySql =
            "UPDATE Activity SET TypeCode=@TypeCode, TypeName=@TypeName, Title=@Title, Status=@Status, IsExpanded=@IsExpanded, " +
            "GroupName=@GroupName, StartTime=@StartTime, EndTime=@EndTime, Location=@Location, HostName=@HostName, RecorderName=@RecorderName, " +
            "TeacherName=@TeacherName, LectureForm=@LectureForm, GuestsText=@GuestsText, ExpectedAdjustNote=@ExpectedAdjustNote, " +
            "CountAsOrgLife=@CountAsOrgLife, Topics=@Topics, Content=@Content, Decision=@Decision, DutyAndDeadline=@DutyAndDeadline, " +
            "ImplementationNote=@ImplementationNote, Remark=@Remark, UpdatedAt=@UpdatedAt WHERE Id=@Id;";

        private const string InsertAttendeeSql =
            "INSERT INTO ActivityAttendee(ActivityId, MemberId, MemberName, ShouldAttend, IsPresent, AbsenceReason, SortOrder, CreatedAt) " +
            "VALUES(@ActivityId, @MemberId, @MemberName, @ShouldAttend, @IsPresent, @AbsenceReason, @SortOrder, @CreatedAt);";

        private const string InsertReviewSql =
            "INSERT INTO DemocraticReview(ActivityId, MemberId, ExcellentVotes, QualifiedVotes, BasicQualifiedVotes, UnqualifiedVotes, " +
            "Grade, Opinion, Remark, CreatedAt, UpdatedAt) VALUES(@ActivityId, @MemberId, @ExcellentVotes, @QualifiedVotes, @BasicQualifiedVotes, " +
            "@UnqualifiedVotes, @Grade, @Opinion, @Remark, @CreatedAt, @UpdatedAt);";

        private readonly DbContext _db;

        public ActivityRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>
        /// 学习会议活动列表筛选。挂 Attendees（不挂 Reviews）。
        /// typeFilter：null / "" 时按 excludeCommitteeDefault 决定（true = 只查非支委会，false = 全部）；
        ///             特殊值 "ALL_INCLUDE_COMMITTEE" = 全部类型；其它具体 TypeCode 按等值查。
        /// status：null / "" / "全部" / "All" 不限；其它按等值。
        /// keyword：匹配 Title / Topics / Content（LIKE 包含，已转义 % _ \）。
        /// from / to：按 StartTime 的日期范围，含首尾两天。默认排序 StartTime DESC, Id DESC。
        /// </summary>
        public List<Activity> GetAllFiltered(DateTime? from, DateTime? to, string typeFilter, string status, string keyword, bool excludeCommitteeDefault)
        {
            return QueryActivities(from, to, typeFilter, status, keyword, excludeCommitteeDefault, false, false);
        }

        /// <summary>支部委员会会议台账列表：固定 TypeCode='BranchCommittee'，keyword 匹配 Title/Topics/Decision/Content，StartTime DESC, Id DESC。</summary>
        public List<Activity> GetCommitteeMeetings(DateTime? from, DateTime? to, string keyword)
        {
            return QueryActivities(from, to, ActivityTypes.BranchCommittee, null, keyword, false, true, false);
        }

        /// <summary>单篇活动详情：按 Id 取，挂 Attendees（SortOrder, Id 升序）与 Reviews；不存在返回 null。</summary>
        public Activity GetById(long id)
        {
            Activity a = null;
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM Activity a WHERE a.Id=@id;", conn))
            {
                cmd.Param("@id", id);
                using (var rd = cmd.ExecuteReader())
                {
                    if (rd.Read()) a = ReadActivity(rd);
                }
            }
            if (a != null)
            {
                var one = new List<Activity> { a };
                LoadAttendees(one);
                LoadReviews(one);
            }
            return a;
        }

        /// <summary>该党员在参会子表出现过的活动列表（挂 Attendees，按 StartTime DESC, Id DESC）。</summary>
        public List<Activity> GetByMemberAttendance(long memberId)
        {
            var list = new List<Activity>();
            string sql = "SELECT " + SelectCols + " FROM Activity a " +
                         "WHERE a.Id IN (SELECT DISTINCT ActivityId FROM ActivityAttendee WHERE MemberId=@memberId) " +
                         "ORDER BY a.StartTime DESC, a.Id DESC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                cmd.Param("@memberId", memberId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadActivity(rd));
                }
            }
            LoadAttendees(list);
            return list;
        }

        /// <summary>已开展且计入组织生活的全部活动（Status='Done' AND CountAsOrgLife=1），批量挂 Attendees，供未参会统计内存扫描。按 StartTime ASC, Id ASC。</summary>
        public List<Activity> GetDoneOrgLifeAll()
        {
            var list = new List<Activity>();
            string sql = "SELECT " + SelectCols + " FROM Activity a " +
                         "WHERE a.Status='Done' AND a.CountAsOrgLife=1 " +
                         "ORDER BY a.StartTime ASC, a.Id ASC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            using (var rd = cmd.ExecuteReader())
            {
                while (rd.Read()) list.Add(ReadActivity(rd));
            }
            LoadAttendees(list);
            return list;
        }

        // ---------------- Word 导出取数：一律按 StartTime ASC, Id ASC 排序并挂 Attendees ----------------

        public List<Activity> GetForWordExport(List<int> ids)
        {
            return GetForWordExportCore(ToLongList(ids));
        }

        public List<Activity> GetForWordExport(List<long> ids)
        {
            return GetForWordExportCore(ids);
        }

        public List<Activity> GetForWordExport(IEnumerable<int> ids)
        {
            return GetForWordExportCore(ToLongList(ids));
        }

        public List<Activity> GetForWordExport(IEnumerable<long> ids)
        {
            if (ids == null) return new List<Activity>();
            return GetForWordExportCore(new List<long>(ids));
        }

        /// <summary>按筛选条件取 Word 导出数据（与 GetAllFiltered 相同筛选，但按 StartTime ASC, Id ASC，挂 Attendees）。</summary>
        public List<Activity> GetForWordExport(DateTime? from, DateTime? to, string typeFilter, string status, string keyword, bool excludeCommitteeDefault)
        {
            return QueryActivities(from, to, typeFilter, status, keyword, excludeCommitteeDefault, false, true);
        }

        /// <summary>
        /// 批量挂载参会人员：每 500 个 ActivityId 一组 IN 查询，按 SortOrder, Id 升序分组到各 Activity.Attendees。
        /// 列表会先被清空为新的空 List；空 / null 列表安全返回。
        /// </summary>
        public void LoadAttendees(List<Activity> list)
        {
            if (list == null || list.Count == 0) return;
            var ids = new List<long>();
            var seen = new HashSet<long>();
            foreach (var a in list)
            {
                if (a == null) continue;
                a.Attendees = new List<ActivityAttendee>();
                if (a.Id > 0 && seen.Add(a.Id)) ids.Add(a.Id);
            }
            if (ids.Count == 0) return;

            var map = new Dictionary<long, List<ActivityAttendee>>();
            using (var conn = _db.Open())
            {
                for (int start = 0; start < ids.Count; start += 500)
                {
                    int count = Math.Min(500, ids.Count - start);
                    var sb = new StringBuilder();
                    sb.Append("SELECT ").Append(ActivityAttendeeRepo.SelectCols).Append(" FROM ActivityAttendee WHERE ActivityId IN (");
                    for (int i = 0; i < count; i++)
                    {
                        if (i > 0) sb.Append(',');
                        sb.Append("@p").Append(i);
                    }
                    sb.Append(") ORDER BY SortOrder ASC, Id ASC;");
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = sb.ToString();
                        for (int i = 0; i < count; i++) cmd.Param("@p" + i, ids[start + i]);
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read())
                            {
                                var att = ActivityAttendeeRepo.Map(rd);
                                List<ActivityAttendee> bucket;
                                if (!map.TryGetValue(att.ActivityId, out bucket))
                                {
                                    bucket = new List<ActivityAttendee>();
                                    map[att.ActivityId] = bucket;
                                }
                                bucket.Add(att);
                            }
                        }
                    }
                }
            }

            foreach (var a in list)
            {
                if (a == null) continue;
                List<ActivityAttendee> bucket;
                a.Attendees = map.TryGetValue(a.Id, out bucket) ? bucket : new List<ActivityAttendee>();
            }
        }

        /// <summary>批量挂载民主评议明细（每 500 个 ActivityId 一组；带 MemberName / ActivityTitle / ActivityStartTime）。</summary>
        public void LoadReviews(List<Activity> list)
        {
            if (list == null || list.Count == 0) return;
            var ids = new List<long>();
            var seen = new HashSet<long>();
            foreach (var a in list)
            {
                if (a == null) continue;
                a.Reviews = new List<DemocraticReview>();
                if (a.Id > 0 && seen.Add(a.Id)) ids.Add(a.Id);
            }
            if (ids.Count == 0) return;

            var map = new Dictionary<long, List<DemocraticReview>>();
            using (var conn = _db.Open())
            {
                for (int start = 0; start < ids.Count; start += 500)
                {
                    int count = Math.Min(500, ids.Count - start);
                    var sb = new StringBuilder();
                    sb.Append("SELECT ").Append(DemocraticReviewRepo.SelectCols).Append(DemocraticReviewRepo.FromJoins).Append("WHERE r.ActivityId IN (");
                    for (int i = 0; i < count; i++)
                    {
                        if (i > 0) sb.Append(',');
                        sb.Append("@p").Append(i);
                    }
                    sb.Append(") ORDER BY r.Id ASC;");
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = sb.ToString();
                        for (int i = 0; i < count; i++) cmd.Param("@p" + i, ids[start + i]);
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read())
                            {
                                var rv = DemocraticReviewRepo.Map(rd);
                                List<DemocraticReview> bucket;
                                if (!map.TryGetValue(rv.ActivityId, out bucket))
                                {
                                    bucket = new List<DemocraticReview>();
                                    map[rv.ActivityId] = bucket;
                                }
                                bucket.Add(rv);
                            }
                        }
                    }
                }
            }

            foreach (var a in list)
            {
                if (a == null) continue;
                List<DemocraticReview> bucket;
                a.Reviews = map.TryGetValue(a.Id, out bucket) ? bucket : new List<DemocraticReview>();
            }
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>
        /// 新增活动（使用调用方连接 / 事务）：先校验，再插主表，并按列表顺序插入 Attendees 与 Reviews。
        /// 返回 int 新 Id 并回填 a.Id 及每个子行 Id / ActivityId / SortOrder / CreatedAt。
        /// 校验失败抛 BusinessException（事务由调用方回滚）。
        /// </summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, Activity a)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (a == null) throw new ArgumentNullException("a");
            NormalizeActivityForWrite(a);
            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(a.CreatedAt)) a.CreatedAt = now;
            if (string.IsNullOrEmpty(a.UpdatedAt)) a.UpdatedAt = now;
            if (a.Attendees == null) a.Attendees = new List<ActivityAttendee>();
            if (a.Reviews == null) a.Reviews = new List<DemocraticReview>();

            // 先整体校验，再写任何一行
            ValidateAttendees(a);
            ValidateReviews(a);

            using (var cmd = new SQLiteCommand(InsertActivitySql, conn, tx))
            {
                BindActivityParams(cmd, a);
                cmd.ExecuteNonQuery();
            }
            long id = RepoHelper.LastInsertRowId(conn, tx);
            a.Id = id;

            for (int i = 0; i < a.Attendees.Count; i++)
            {
                var att = a.Attendees[i];
                if (att == null) continue;
                InsertAttendeeRow(conn, tx, id, att, i);
            }
            for (int i = 0; i < a.Reviews.Count; i++)
            {
                var rv = a.Reviews[i];
                if (rv == null) continue;
                InsertReviewRow(conn, tx, id, rv);
            }
            return (int)id;
        }

        /// <summary>
        /// 更新活动（使用调用方连接 / 事务）：
        /// 先更新主表；syncAttendees=true 时校验后 DELETE 该活动全部参会行再按列表顺序重插；
        /// syncReviews=true 时同样整批替换民主评议明细；false 时不动对应子表。
        /// 绝不在本方法内修改 FundTransaction 的 ActivityId；关联流水的置空只在 Delete 中发生。
        /// </summary>
        public void UpdateWithChildren(SQLiteConnection conn, SQLiteTransaction tx, Activity a, bool syncAttendees, bool syncReviews)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (a == null) throw new ArgumentNullException("a");
            NormalizeActivityForWrite(a);
            a.UpdatedAt = RepoHelper.Now();
            if (a.Attendees == null) a.Attendees = new List<ActivityAttendee>();
            if (a.Reviews == null) a.Reviews = new List<DemocraticReview>();

            // 写入任何一行之前先校验本次会同步的子表
            if (syncAttendees) ValidateAttendees(a);
            if (syncReviews) ValidateReviews(a);

            using (var cmd = new SQLiteCommand(UpdateActivitySql, conn, tx))
            {
                BindActivityParams(cmd, a);
                cmd.ExecuteNonQuery();
            }

            if (syncAttendees)
            {
                using (var cmd = new SQLiteCommand("DELETE FROM ActivityAttendee WHERE ActivityId=@ActivityId;", conn, tx))
                {
                    cmd.Param("@ActivityId", a.Id);
                    cmd.ExecuteNonQuery();
                }
                for (int i = 0; i < a.Attendees.Count; i++)
                {
                    var att = a.Attendees[i];
                    if (att == null) continue;
                    InsertAttendeeRow(conn, tx, a.Id, att, i);
                }
            }

            if (syncReviews)
            {
                using (var cmd = new SQLiteCommand("DELETE FROM DemocraticReview WHERE ActivityId=@ActivityId;", conn, tx))
                {
                    cmd.Param("@ActivityId", a.Id);
                    cmd.ExecuteNonQuery();
                }
                for (int i = 0; i < a.Reviews.Count; i++)
                {
                    var rv = a.Reviews[i];
                    if (rv == null) continue;
                    InsertReviewRow(conn, tx, a.Id, rv);
                }
            }
        }

        /// <summary>
        /// 删除活动（使用调用方连接 / 事务）：
        /// 先把关联 FundTransaction 的 ActivityId 置 NULL（并刷新其 UpdatedAt，不动金额等其它字段），
        /// 再删子表及活动主表（即使连接未开启外键也保证无孤儿行）。
        /// </summary>
        public void Delete(SQLiteConnection conn, SQLiteTransaction tx, long id)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            string now = RepoHelper.Now();
            using (var cmd = new SQLiteCommand("UPDATE FundTransaction SET ActivityId=NULL, UpdatedAt=@now WHERE ActivityId=@id;", conn, tx))
            {
                cmd.Param("@now", now);
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
            using (var cmd = new SQLiteCommand("DELETE FROM ActivityAttendee WHERE ActivityId=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
            using (var cmd = new SQLiteCommand("DELETE FROM DemocraticReview WHERE ActivityId=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
            using (var cmd = new SQLiteCommand("DELETE FROM Activity WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版：自开连接并开启事务）

        public int Insert(Activity a)
        {
            if (a == null) throw new ArgumentNullException("a");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, a);
            });
        }

        public void UpdateWithChildren(Activity a, bool syncAttendees, bool syncReviews)
        {
            if (a == null) throw new ArgumentNullException("a");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                UpdateWithChildren(conn, tx, a, syncAttendees, syncReviews);
            });
        }

        public void Delete(long id)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Delete(conn, tx, id);
            });
        }

        // ------------------------------------------------------------------ 内部：查询 / 映射

        private List<Activity> QueryActivities(DateTime? from, DateTime? to, string typeFilter, string status, string keyword,
            bool excludeCommitteeDefault, bool keywordIncludesDecision, bool orderAsc)
        {
            var list = new List<Activity>();
            var sb = new StringBuilder();
            sb.Append("SELECT ").Append(SelectCols).Append(" FROM Activity a WHERE 1=1");

            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                if (from.HasValue)
                {
                    sb.Append(" AND a.StartTime >= @fromTime");
                    cmd.Param("@fromTime", DateHelper.ToMinuteDb(from.Value.Date));
                }
                if (to.HasValue)
                {
                    sb.Append(" AND a.StartTime < @toTime");
                    cmd.Param("@toTime", DateHelper.ToMinuteDb(to.Value.Date.AddDays(1)));
                }

                string tf = (typeFilter ?? "").Trim();
                if (tf.Length == 0)
                {
                    if (excludeCommitteeDefault)
                    {
                        sb.Append(" AND a.TypeCode <> @committeeCode");
                        cmd.Param("@committeeCode", ActivityTypes.BranchCommittee);
                    }
                }
                else if (string.Equals(tf, "ALL_INCLUDE_COMMITTEE", StringComparison.OrdinalIgnoreCase))
                {
                    // 不限定类型：全部（含支委会）
                }
                else
                {
                    sb.Append(" AND a.TypeCode = @typeCode");
                    cmd.Param("@typeCode", tf);
                }

                string st = (status ?? "").Trim();
                if (st.Length > 0 && !string.Equals(st, "All", StringComparison.OrdinalIgnoreCase) && st != "全部")
                {
                    sb.Append(" AND a.Status = @status");
                    cmd.Param("@status", st);
                }

                string kw = (keyword ?? "").Trim();
                if (kw.Length > 0)
                {
                    if (keywordIncludesDecision)
                        sb.Append(" AND (IFNULL(a.Title,'') LIKE @kw ESCAPE '\\' OR IFNULL(a.Topics,'') LIKE @kw ESCAPE '\\' OR IFNULL(a.Decision,'') LIKE @kw ESCAPE '\\' OR IFNULL(a.Content,'') LIKE @kw ESCAPE '\\')");
                    else
                        sb.Append(" AND (IFNULL(a.Title,'') LIKE @kw ESCAPE '\\' OR IFNULL(a.Topics,'') LIKE @kw ESCAPE '\\' OR IFNULL(a.Content,'') LIKE @kw ESCAPE '\\')");
                    cmd.Param("@kw", RepoHelper.LikeContains(kw));
                }

                sb.Append(orderAsc ? " ORDER BY a.StartTime ASC, a.Id ASC;" : " ORDER BY a.StartTime DESC, a.Id DESC;");
                cmd.CommandText = sb.ToString();
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadActivity(rd));
                }
            }
            LoadAttendees(list);
            return list;
        }

        private List<Activity> GetForWordExportCore(List<long> ids)
        {
            var result = new List<Activity>();
            if (ids == null || ids.Count == 0) return result;
            var distinct = new List<long>();
            var seen = new HashSet<long>();
            foreach (long id in ids)
            {
                if (id > 0 && seen.Add(id)) distinct.Add(id);
            }
            if (distinct.Count == 0) return result;

            using (var conn = _db.Open())
            {
                for (int start = 0; start < distinct.Count; start += 500)
                {
                    int count = Math.Min(500, distinct.Count - start);
                    var sb = new StringBuilder();
                    sb.Append("SELECT ").Append(SelectCols).Append(" FROM Activity a WHERE a.Id IN (");
                    for (int i = 0; i < count; i++)
                    {
                        if (i > 0) sb.Append(',');
                        sb.Append("@p").Append(i);
                    }
                    sb.Append(");");
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = sb.ToString();
                        for (int i = 0; i < count; i++) cmd.Param("@p" + i, distinct[start + i]);
                        using (var rd = cmd.ExecuteReader())
                        {
                            while (rd.Read()) result.Add(ReadActivity(rd));
                        }
                    }
                }
            }
            result.Sort(delegate(Activity x, Activity y)
            {
                int c = x.StartTime.CompareTo(y.StartTime);
                if (c != 0) return c;
                return x.Id.CompareTo(y.Id);
            });
            LoadAttendees(result);
            return result;
        }

        private static List<long> ToLongList(IEnumerable<int> ids)
        {
            var result = new List<long>();
            if (ids != null)
            {
                foreach (int id in ids) result.Add(id);
            }
            return result;
        }

        internal static Activity ReadActivity(SQLiteDataReader rd)
        {
            var a = new Activity();
            a.Id = RepoHelper.GetLong(rd, "Id");
            a.TypeCode = RepoHelper.GetStrNonNull(rd, "TypeCode");
            a.TypeName = RepoHelper.GetStrNonNull(rd, "TypeName");
            a.Title = RepoHelper.GetStrNonNull(rd, "Title");
            a.Status = RepoHelper.GetStrNonNull(rd, "Status");
            a.IsExpanded = RepoHelper.GetBool(rd, "IsExpanded");
            a.GroupName = RepoHelper.GetStrNonNull(rd, "GroupName");
            a.StartTime = RepoHelper.GetMin(rd, "StartTime");
            a.EndTime = RepoHelper.GetMinN(rd, "EndTime");
            a.Location = RepoHelper.GetStrNonNull(rd, "Location");
            a.HostName = RepoHelper.GetStrNonNull(rd, "HostName");
            a.RecorderName = RepoHelper.GetStrNonNull(rd, "RecorderName");
            a.TeacherName = RepoHelper.GetStrNonNull(rd, "TeacherName");
            a.LectureForm = RepoHelper.GetStrNonNull(rd, "LectureForm");
            a.GuestsText = RepoHelper.GetStrNonNull(rd, "GuestsText");
            a.ExpectedAdjustNote = RepoHelper.GetStrNonNull(rd, "ExpectedAdjustNote");
            a.CountAsOrgLife = RepoHelper.GetBool(rd, "CountAsOrgLife");
            a.Topics = RepoHelper.GetStrNonNull(rd, "Topics");
            a.Content = RepoHelper.GetStrNonNull(rd, "Content");
            a.Decision = RepoHelper.GetStrNonNull(rd, "Decision");
            a.DutyAndDeadline = RepoHelper.GetStrNonNull(rd, "DutyAndDeadline");
            a.ImplementationNote = RepoHelper.GetStrNonNull(rd, "ImplementationNote");
            a.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            a.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            a.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            a.Attendees = new List<ActivityAttendee>();
            a.Reviews = new List<DemocraticReview>();
            return a;
        }

        // ------------------------------------------------------------------ 内部：规范化 / 校验 / 绑定 / 子表写入

        private static void NormalizeActivityForWrite(Activity a)
        {
            a.TypeCode = RepoHelper.TrimToEmpty(a.TypeCode);
            a.TypeName = RepoHelper.TrimToEmpty(a.TypeName);
            a.Title = RepoHelper.TrimToEmpty(a.Title);
            string st = (a.Status ?? "").Trim();
            a.Status = st.Length == 0 ? ActivityStatus.Plan : st;
            a.GroupName = RepoHelper.TrimToEmpty(a.GroupName);
            a.Location = RepoHelper.TrimToEmpty(a.Location);
            a.HostName = RepoHelper.TrimToEmpty(a.HostName);
            a.RecorderName = RepoHelper.TrimToEmpty(a.RecorderName);
            a.TeacherName = RepoHelper.TrimToEmpty(a.TeacherName);
            a.LectureForm = RepoHelper.TrimToEmpty(a.LectureForm);
            a.GuestsText = RepoHelper.TrimToEmpty(a.GuestsText);
            a.ExpectedAdjustNote = RepoHelper.TrimToEmpty(a.ExpectedAdjustNote);
            // 长文本仅做 null → ""，保留用户输入的原始排版
            a.Topics = a.Topics ?? "";
            a.Content = a.Content ?? "";
            a.Decision = a.Decision ?? "";
            a.DutyAndDeadline = a.DutyAndDeadline ?? "";
            a.ImplementationNote = a.ImplementationNote ?? "";
            a.Remark = a.Remark ?? "";
        }

        /// <summary>
        /// 参会行校验：
        /// 1) 未关联党员档案的临时行不能 ShouldAttend=true（与表 CHECK 约束一致）；
        /// 2) MemberId 非空的行不得重复；
        /// 3) Status=Done 时所有 ShouldAttend &amp;&amp; !IsPresent 的行 AbsenceReason 必须非空。
        /// </summary>
        private static void ValidateAttendees(Activity a)
        {
            var attendees = a.Attendees ?? new List<ActivityAttendee>();
            var missingReason = new List<string>();
            var seen = new HashSet<long>();
            foreach (var att in attendees)
            {
                if (att == null) continue;
                if (!att.MemberId.HasValue)
                {
                    if (att.ShouldAttend)
                        throw new BusinessException("临时参会人员「" + (att.MemberName ?? "") + "」未关联党员档案，不能计入「应到」；请取消该行的应到标记（不计入应到基数）。");
                    continue;
                }
                if (!seen.Add(att.MemberId.Value))
                    throw new BusinessException("参会名单中存在重复的党员「" + (att.MemberName ?? "") + "」，请删除重复行后再保存。");
                if (a.Status == ActivityStatus.Done && att.ShouldAttend && !att.IsPresent && string.IsNullOrWhiteSpace(att.AbsenceReason))
                {
                    missingReason.Add(string.IsNullOrEmpty(att.MemberName) ? ("党员#" + att.MemberId.Value) : att.MemberName);
                }
            }
            if (missingReason.Count > 0)
                throw new BusinessException("状态为「已开展」时，应到未出席人员必须填写缺席原因：" + string.Join("、", missingReason) + "。");
        }

        /// <summary>民主评议明细校验：仅「民主评议党员」类型活动可带明细；党员不重复；等次合法；票数非负。</summary>
        private static void ValidateReviews(Activity a)
        {
            if (a.Reviews == null || a.Reviews.Count == 0) return;
            if (!string.Equals(a.TypeCode, ActivityTypes.DemocraticReview, StringComparison.Ordinal))
                throw new BusinessException("只有「民主评议党员」类型的活动可以保存民主评议明细。");
            var seen = new HashSet<long>();
            foreach (var rv in a.Reviews)
            {
                if (rv == null) continue;
                if (!seen.Add(rv.MemberId))
                    throw new BusinessException("民主评议明细中存在重复的党员记录，请删除重复行后再保存。");
                string grade = (rv.Grade ?? "").Trim();
                bool gradeOk = false;
                foreach (string g in ReviewGrades.All)
                {
                    if (string.Equals(g, grade, StringComparison.Ordinal)) { gradeOk = true; break; }
                }
                if (!gradeOk)
                    throw new BusinessException("民主评议结果必须为「优秀」「合格」「基本合格」「不合格」之一" + (string.IsNullOrEmpty(rv.MemberName) ? "" : "（" + rv.MemberName + "）") + "。");
                if ((rv.ExcellentVotes.HasValue && rv.ExcellentVotes.Value < 0) ||
                    (rv.QualifiedVotes.HasValue && rv.QualifiedVotes.Value < 0) ||
                    (rv.BasicQualifiedVotes.HasValue && rv.BasicQualifiedVotes.Value < 0) ||
                    (rv.UnqualifiedVotes.HasValue && rv.UnqualifiedVotes.Value < 0))
                    throw new BusinessException("民主评议票数不能为负数" + (string.IsNullOrEmpty(rv.MemberName) ? "" : "（" + rv.MemberName + "）") + "。");
            }
        }

        private static void BindActivityParams(SQLiteCommand cmd, Activity a)
        {
            cmd.Param("@Id", a.Id);
            cmd.Param("@TypeCode", a.TypeCode ?? "");
            cmd.Param("@TypeName", a.TypeName ?? "");
            cmd.Param("@Title", a.Title ?? "");
            cmd.Param("@Status", a.Status ?? ActivityStatus.Plan);
            cmd.Param("@IsExpanded", a.IsExpanded ? 1 : 0);
            cmd.Param("@GroupName", a.GroupName ?? "");
            cmd.Param("@StartTime", DateHelper.ToMinuteDb(a.StartTime));
            cmd.Param("@EndTime", DateHelper.ToMinuteDb(a.EndTime));
            cmd.Param("@Location", a.Location ?? "");
            cmd.Param("@HostName", a.HostName ?? "");
            cmd.Param("@RecorderName", a.RecorderName ?? "");
            cmd.Param("@TeacherName", a.TeacherName ?? "");
            cmd.Param("@LectureForm", a.LectureForm ?? "");
            cmd.Param("@GuestsText", a.GuestsText ?? "");
            cmd.Param("@ExpectedAdjustNote", a.ExpectedAdjustNote ?? "");
            cmd.Param("@CountAsOrgLife", a.CountAsOrgLife ? 1 : 0);
            cmd.Param("@Topics", a.Topics ?? "");
            cmd.Param("@Content", a.Content ?? "");
            cmd.Param("@Decision", a.Decision ?? "");
            cmd.Param("@DutyAndDeadline", a.DutyAndDeadline ?? "");
            cmd.Param("@ImplementationNote", a.ImplementationNote ?? "");
            cmd.Param("@Remark", a.Remark ?? "");
            cmd.Param("@CreatedAt", a.CreatedAt ?? "");
            cmd.Param("@UpdatedAt", a.UpdatedAt ?? "");
        }

        private static void InsertAttendeeRow(SQLiteConnection conn, SQLiteTransaction tx, long activityId, ActivityAttendee att, int sortOrder)
        {
            att.ActivityId = activityId;
            att.MemberName = RepoHelper.TrimToEmpty(att.MemberName);
            att.AbsenceReason = RepoHelper.TrimToEmpty(att.AbsenceReason);
            att.SortOrder = sortOrder;
            if (string.IsNullOrEmpty(att.CreatedAt)) att.CreatedAt = RepoHelper.Now();
            using (var cmd = new SQLiteCommand(InsertAttendeeSql, conn, tx))
            {
                cmd.Param("@ActivityId", activityId);
                cmd.Param("@MemberId", att.MemberId.HasValue ? (object)att.MemberId.Value : null);
                cmd.Param("@MemberName", att.MemberName ?? "");
                cmd.Param("@ShouldAttend", att.ShouldAttend ? 1 : 0);
                cmd.Param("@IsPresent", att.IsPresent ? 1 : 0);
                cmd.Param("@AbsenceReason", att.AbsenceReason ?? "");
                cmd.Param("@SortOrder", att.SortOrder);
                cmd.Param("@CreatedAt", att.CreatedAt ?? "");
                cmd.ExecuteNonQuery();
            }
            att.Id = RepoHelper.LastInsertRowId(conn, tx);
        }

        private static void InsertReviewRow(SQLiteConnection conn, SQLiteTransaction tx, long activityId, DemocraticReview rv)
        {
            rv.ActivityId = activityId;
            rv.Grade = RepoHelper.TrimToEmpty(rv.Grade);
            rv.Opinion = rv.Opinion ?? "";
            rv.Remark = rv.Remark ?? "";
            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(rv.CreatedAt)) rv.CreatedAt = now;
            rv.UpdatedAt = now;
            using (var cmd = new SQLiteCommand(InsertReviewSql, conn, tx))
            {
                cmd.Param("@ActivityId", activityId);
                cmd.Param("@MemberId", rv.MemberId);
                cmd.Param("@ExcellentVotes", rv.ExcellentVotes.HasValue ? (object)rv.ExcellentVotes.Value : null);
                cmd.Param("@QualifiedVotes", rv.QualifiedVotes.HasValue ? (object)rv.QualifiedVotes.Value : null);
                cmd.Param("@BasicQualifiedVotes", rv.BasicQualifiedVotes.HasValue ? (object)rv.BasicQualifiedVotes.Value : null);
                cmd.Param("@UnqualifiedVotes", rv.UnqualifiedVotes.HasValue ? (object)rv.UnqualifiedVotes.Value : null);
                cmd.Param("@Grade", rv.Grade ?? "");
                cmd.Param("@Opinion", rv.Opinion ?? "");
                cmd.Param("@Remark", rv.Remark ?? "");
                cmd.Param("@CreatedAt", rv.CreatedAt ?? now);
                cmd.Param("@UpdatedAt", rv.UpdatedAt ?? now);
                cmd.ExecuteNonQuery();
            }
            rv.Id = RepoHelper.LastInsertRowId(conn, tx);
        }
    }
}
