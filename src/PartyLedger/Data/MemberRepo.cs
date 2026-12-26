using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Data
{
    /// <summary>党员档案仓储。</summary>
    public class MemberRepo
    {
        private const string SelectCols =
            "m.Id, m.Name, m.IdCard, m.Phone, m.WorkUnit, m.AdminDuty, m.WorkUnitAddress, " +
            "m.JoinDate, m.JoinBranchDate, m.LeaveBranchDate, m.Remark, m.CreatedAt, m.UpdatedAt";

        private readonly DbContext _db;

        public MemberRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>
        /// 党员列表。keyword 匹配姓名 / 身份证号 / 联系电话 / 工作单位（空 = 不限）。
        /// rosterFilter："OnRoster" 在册（未填转出日期）、"Transferred" 已转出、其它 / null / 空 = 全部。
        /// 按 Name, Id 升序。
        /// </summary>
        public List<Member> GetAll(string keyword, string rosterFilter)
        {
            var list = new List<Member>();
            var sb = new StringBuilder();
            sb.Append("SELECT ").Append(SelectCols).Append(" FROM Member m WHERE 1=1");

            string rf = (rosterFilter ?? "").Trim();
            if (string.Equals(rf, "OnRoster", StringComparison.OrdinalIgnoreCase))
                sb.Append(" AND m.LeaveBranchDate IS NULL");
            else if (string.Equals(rf, "Transferred", StringComparison.OrdinalIgnoreCase))
                sb.Append(" AND m.LeaveBranchDate IS NOT NULL");

            string kw = (keyword ?? "").Trim();
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                if (kw.Length > 0)
                {
                    sb.Append(" AND (IFNULL(m.Name,'') LIKE @kw ESCAPE '\\' OR IFNULL(m.Phone,'') LIKE @kw ESCAPE '\\' OR IFNULL(m.IdCard,'') LIKE @kw ESCAPE '\\' OR IFNULL(m.WorkUnit,'') LIKE @kw ESCAPE '\\')");
                    cmd.Param("@kw", RepoHelper.LikeContains(kw));
                }
                sb.Append(" ORDER BY m.Name ASC, m.Id ASC;");
                cmd.CommandText = sb.ToString();
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadMember(rd));
                }
            }
            return list;
        }

        public Member GetById(long id)
        {
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM Member m WHERE m.Id=@id;", conn))
            {
                cmd.Param("@id", id);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadMember(rd) : null;
                }
            }
        }

        public Member GetByIdCard(string idCard)
        {
            string normalized = IdCardHelper.Normalize(idCard);
            if (normalized.Length == 0) return null;
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM Member m WHERE m.IdCard=@idCard LIMIT 1;", conn))
            {
                cmd.Param("@idCard", normalized);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadMember(rd) : null;
                }
            }
        }

        /// <summary>
        /// 按规范化身份证号找同名（或重名）党员：存在其它记录（Id &lt;&gt; excludeId）使用同一身份证号时返回其姓名，否则返回 null。
        /// </summary>
        public string FindNameByIdCard(string idCard, long excludeId)
        {
            string normalized = IdCardHelper.Normalize(idCard);
            if (normalized.Length == 0) return null;
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT Name FROM Member WHERE IdCard=@idCard AND Id<>@excludeId LIMIT 1;", conn))
            {
                cmd.Param("@idCard", normalized);
                cmd.Param("@excludeId", excludeId);
                object v = cmd.ExecuteScalar();
                return v == null || v == DBNull.Value ? null : Convert.ToString(v);
            }
        }

        /// <summary>按姓名精确查找（录入时重名提示 / 选择用）。onlyOnRoster=true 时只查未转出党员。</summary>
        public List<Member> GetByNameExact(string name, bool onlyOnRoster)
        {
            var list = new List<Member>();
            string n = (name ?? "").Trim();
            if (n.Length == 0) return list;
            var sb = new StringBuilder();
            sb.Append("SELECT ").Append(SelectCols).Append(" FROM Member m WHERE m.Name=@name");
            if (onlyOnRoster) sb.Append(" AND m.LeaveBranchDate IS NULL");
            sb.Append(" ORDER BY m.Id ASC;");
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sb.ToString(), conn))
            {
                cmd.Param("@name", n);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadMember(rd));
                }
            }
            return list;
        }

        /// <summary>供下拉选择用的党员列表（默认只要在册党员）。</summary>
        public List<Member> GetAllForPick(bool includeTransferred)
        {
            var list = new List<Member>();
            string sql = "SELECT " + SelectCols + " FROM Member m " +
                         (includeTransferred ? "" : "WHERE m.LeaveBranchDate IS NULL ") +
                         "ORDER BY m.Name ASC, m.Id ASC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            using (var rd = cmd.ExecuteReader())
            {
                while (rd.Read()) list.Add(ReadMember(rd));
            }
            return list;
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>新增党员（使用调用方连接 / 事务），返回 int 形式的新 Id 并回填 m.Id。身份证号重复抛 BusinessException。</summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, Member m)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (m == null) throw new ArgumentNullException("m");
            NormalizeForWrite(m);
            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(m.CreatedAt)) m.CreatedAt = now;
            if (string.IsNullOrEmpty(m.UpdatedAt)) m.UpdatedAt = now;

            const string sql =
                "INSERT INTO Member(Name, IdCard, Phone, WorkUnit, AdminDuty, WorkUnitAddress, JoinDate, JoinBranchDate, LeaveBranchDate, Remark, CreatedAt, UpdatedAt) " +
                "VALUES(@Name, @IdCard, @Phone, @WorkUnit, @AdminDuty, @WorkUnitAddress, @JoinDate, @JoinBranchDate, @LeaveBranchDate, @Remark, @CreatedAt, @UpdatedAt);";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    BindMemberParams(cmd, m);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "Member.IdCard")) throw BuildDuplicateIdCardException(conn, tx, m.IdCard, ex);
                throw;
            }
            long id = RepoHelper.LastInsertRowId(conn, tx);
            m.Id = id;
            return (int)id;
        }

        /// <summary>更新党员（使用调用方连接 / 事务）。</summary>
        public void Update(SQLiteConnection conn, SQLiteTransaction tx, Member m)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (m == null) throw new ArgumentNullException("m");
            NormalizeForWrite(m);
            m.UpdatedAt = RepoHelper.Now();

            const string sql =
                "UPDATE Member SET Name=@Name, IdCard=@IdCard, Phone=@Phone, WorkUnit=@WorkUnit, AdminDuty=@AdminDuty, " +
                "WorkUnitAddress=@WorkUnitAddress, JoinDate=@JoinDate, JoinBranchDate=@JoinBranchDate, LeaveBranchDate=@LeaveBranchDate, " +
                "Remark=@Remark, UpdatedAt=@UpdatedAt WHERE Id=@Id;";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    BindMemberParams(cmd, m);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "Member.IdCard")) throw BuildDuplicateIdCardException(conn, tx, m.IdCard, ex);
                throw;
            }
        }

        /// <summary>统计某党员关联的子表行数：党费、参会、民主评议、考勤豁免。</summary>
        public void GetLinkedCounts(long memberId, out int dues, out int attendees, out int reviews, out int exemptions)
        {
            using (var conn = _db.Open())
            {
                GetLinkedCounts(conn, null, memberId, out dues, out attendees, out reviews, out exemptions);
            }
        }

        public void GetLinkedCounts(SQLiteConnection conn, SQLiteTransaction tx, long memberId, out int dues, out int attendees, out int reviews, out int exemptions)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            const string sql =
                "SELECT " +
                "(SELECT COUNT(*) FROM DuesRecord WHERE MemberId=@id), " +
                "(SELECT COUNT(*) FROM ActivityAttendee WHERE MemberId=@id), " +
                "(SELECT COUNT(*) FROM DemocraticReview WHERE MemberId=@id), " +
                "(SELECT COUNT(*) FROM AttendanceExemption WHERE MemberId=@id);";
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.Param("@id", memberId);
                using (var rd = cmd.ExecuteReader())
                {
                    if (rd.Read())
                    {
                        dues = Convert.ToInt32(rd.GetValue(0));
                        attendees = Convert.ToInt32(rd.GetValue(1));
                        reviews = Convert.ToInt32(rd.GetValue(2));
                        exemptions = Convert.ToInt32(rd.GetValue(3));
                    }
                    else
                    {
                        dues = 0; attendees = 0; reviews = 0; exemptions = 0;
                    }
                }
            }
        }

        /// <summary>
        /// 删除党员及其党费 / 民主评议 / 参会 / 考勤豁免子记录（使用调用方连接 / 事务）。
        /// 不触碰 FundTransaction（经办人仅为文本，无外键）。
        /// </summary>
        public void DeleteWithChildren(SQLiteConnection conn, SQLiteTransaction tx, long memberId)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            string[] sqls =
            {
                "DELETE FROM DuesRecord WHERE MemberId=@id;",
                "DELETE FROM DemocraticReview WHERE MemberId=@id;",
                "DELETE FROM ActivityAttendee WHERE MemberId=@id;",
                "DELETE FROM AttendanceExemption WHERE MemberId=@id;",
                "DELETE FROM Member WHERE Id=@id;"
            };
            foreach (string sql in sqls)
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    cmd.Param("@id", memberId);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        // ------------------------------------------------------------------ 写入（独立版：自开连接并开启事务）

        public int Insert(Member m)
        {
            if (m == null) throw new ArgumentNullException("m");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, m);
            });
        }

        public void Update(Member m)
        {
            if (m == null) throw new ArgumentNullException("m");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Update(conn, tx, m);
            });
        }

        public void DeleteWithChildren(long memberId)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                DeleteWithChildren(conn, tx, memberId);
            });
        }

        // ------------------------------------------------------------------ 内部

        private static void NormalizeForWrite(Member m)
        {
            m.Name = RepoHelper.TrimToEmpty(m.Name);
            m.IdCard = IdCardHelper.Normalize(m.IdCard);
            m.Phone = RepoHelper.TrimToEmpty(m.Phone);
            m.WorkUnit = RepoHelper.TrimToEmpty(m.WorkUnit);
            m.AdminDuty = RepoHelper.TrimToEmpty(m.AdminDuty);
            m.WorkUnitAddress = RepoHelper.TrimToEmpty(m.WorkUnitAddress);
            m.Remark = RepoHelper.TrimToEmpty(m.Remark);
        }

        private static void BindMemberParams(SQLiteCommand cmd, Member m)
        {
            cmd.Param("@Id", m.Id);
            cmd.Param("@Name", m.Name ?? "");
            cmd.Param("@IdCard", m.IdCard ?? "");
            cmd.Param("@Phone", m.Phone ?? "");
            cmd.Param("@WorkUnit", m.WorkUnit ?? "");
            cmd.Param("@AdminDuty", m.AdminDuty ?? "");
            cmd.Param("@WorkUnitAddress", m.WorkUnitAddress ?? "");
            cmd.Param("@JoinDate", DateHelper.ToDb(m.JoinDate));
            cmd.Param("@JoinBranchDate", DateHelper.ToDb(m.JoinBranchDate));
            cmd.Param("@LeaveBranchDate", DateHelper.ToDb(m.LeaveBranchDate));
            cmd.Param("@Remark", m.Remark ?? "");
            cmd.Param("@CreatedAt", m.CreatedAt ?? "");
            cmd.Param("@UpdatedAt", m.UpdatedAt ?? "");
        }

        private static BusinessException BuildDuplicateIdCardException(SQLiteConnection conn, SQLiteTransaction tx, string idCard, Exception inner)
        {
            string existingName = null;
            try
            {
                using (var cmd = new SQLiteCommand("SELECT Name FROM Member WHERE IdCard=@c LIMIT 1;", conn, tx))
                {
                    cmd.Param("@c", idCard ?? "");
                    object v = cmd.ExecuteScalar();
                    existingName = v == null || v == DBNull.Value ? null : Convert.ToString(v);
                }
            }
            catch
            {
                // 仅用于拼接提示，查询失败不影响异常语义。
            }
            if (string.IsNullOrEmpty(existingName)) existingName = "未知";
            return new BusinessException("该身份证号已存在于党员档案中（" + existingName + "），请勿重复建档。", inner);
        }

        internal static Member ReadMember(SQLiteDataReader rd)
        {
            var m = new Member();
            m.Id = RepoHelper.GetLong(rd, "Id");
            m.Name = RepoHelper.GetStrNonNull(rd, "Name");
            m.IdCard = RepoHelper.GetStrNonNull(rd, "IdCard");
            m.Phone = RepoHelper.GetStrNonNull(rd, "Phone");
            m.WorkUnit = RepoHelper.GetStrNonNull(rd, "WorkUnit");
            m.AdminDuty = RepoHelper.GetStrNonNull(rd, "AdminDuty");
            m.WorkUnitAddress = RepoHelper.GetStrNonNull(rd, "WorkUnitAddress");
            m.JoinDate = RepoHelper.GetDateN(rd, "JoinDate");
            m.JoinBranchDate = RepoHelper.GetDateN(rd, "JoinBranchDate");
            m.LeaveBranchDate = RepoHelper.GetDateN(rd, "LeaveBranchDate");
            m.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            m.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            m.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            return m;
        }
    }
}
