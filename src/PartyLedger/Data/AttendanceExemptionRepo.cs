using System;
using System.Collections.Generic;
using System.Data.SQLite;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Data
{
    /// <summary>考勤豁免记录仓储（某党员在某段年月区间内不纳入应到基数）。</summary>
    public class AttendanceExemptionRepo
    {
        private const string SelectCols = "Id, MemberId, StartMonth, EndMonth, Reason, CreatedAt, UpdatedAt";
        private readonly DbContext _db;

        public AttendanceExemptionRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>某党员的全部豁免记录（起始月份升序）。</summary>
        public List<AttendanceExemption> GetByMember(long memberId)
        {
            var list = new List<AttendanceExemption>();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM AttendanceExemption WHERE MemberId=@memberId ORDER BY StartMonth ASC, Id ASC;", conn))
            {
                cmd.Param("@memberId", memberId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadExemption(rd));
                }
            }
            return list;
        }

        /// <summary>全部豁免记录（管理员 / 统计用）。</summary>
        public List<AttendanceExemption> GetAll()
        {
            var list = new List<AttendanceExemption>();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM AttendanceExemption ORDER BY MemberId ASC, StartMonth ASC, Id ASC;", conn))
            using (var rd = cmd.ExecuteReader())
            {
                while (rd.Read()) list.Add(ReadExemption(rd));
            }
            return list;
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>新增豁免记录（使用调用方连接 / 事务），返回 int 新 Id 并回填 e.Id。EndMonth 空白存 NULL。</summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, AttendanceExemption e)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (e == null) throw new ArgumentNullException("e");
            NormalizeForWrite(e);
            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(e.CreatedAt)) e.CreatedAt = now;
            if (string.IsNullOrEmpty(e.UpdatedAt)) e.UpdatedAt = now;

            const string sql =
                "INSERT INTO AttendanceExemption(MemberId, StartMonth, EndMonth, Reason, CreatedAt, UpdatedAt) " +
                "VALUES(@MemberId, @StartMonth, @EndMonth, @Reason, @CreatedAt, @UpdatedAt);";
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                BindParams(cmd, e);
                cmd.ExecuteNonQuery();
            }
            long id = RepoHelper.LastInsertRowId(conn, tx);
            e.Id = id;
            return (int)id;
        }

        /// <summary>更新豁免记录（使用调用方连接 / 事务）。</summary>
        public void Update(SQLiteConnection conn, SQLiteTransaction tx, AttendanceExemption e)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (e == null) throw new ArgumentNullException("e");
            NormalizeForWrite(e);
            e.UpdatedAt = RepoHelper.Now();

            const string sql =
                "UPDATE AttendanceExemption SET MemberId=@MemberId, StartMonth=@StartMonth, EndMonth=@EndMonth, Reason=@Reason, UpdatedAt=@UpdatedAt WHERE Id=@Id;";
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                BindParams(cmd, e);
                cmd.Param("@Id", e.Id);
                cmd.ExecuteNonQuery();
            }
        }

        /// <summary>删除豁免记录（使用调用方连接 / 事务）。</summary>
        public void Delete(SQLiteConnection conn, SQLiteTransaction tx, long id)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            using (var cmd = new SQLiteCommand("DELETE FROM AttendanceExemption WHERE Id=@Id;", conn, tx))
            {
                cmd.Param("@Id", id);
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版）

        public int Insert(AttendanceExemption e)
        {
            if (e == null) throw new ArgumentNullException("e");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, e);
            });
        }

        public void Update(AttendanceExemption e)
        {
            if (e == null) throw new ArgumentNullException("e");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Update(conn, tx, e);
            });
        }

        public void Delete(long id)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Delete(conn, tx, id);
            });
        }

        // ------------------------------------------------------------------ 内部

        private static void NormalizeForWrite(AttendanceExemption e)
        {
            e.StartMonth = RepoHelper.TrimToEmpty(e.StartMonth);
            e.EndMonth = RepoHelper.NullIfBlank(e.EndMonth);
            e.Reason = RepoHelper.TrimToEmpty(e.Reason);
        }

        private static void BindParams(SQLiteCommand cmd, AttendanceExemption e)
        {
            cmd.Param("@MemberId", e.MemberId);
            cmd.Param("@StartMonth", e.StartMonth ?? "");
            cmd.Param("@EndMonth", e.EndMonth);
            cmd.Param("@Reason", e.Reason ?? "");
            cmd.Param("@CreatedAt", e.CreatedAt ?? "");
            cmd.Param("@UpdatedAt", e.UpdatedAt ?? "");
        }

        internal static AttendanceExemption ReadExemption(SQLiteDataReader rd)
        {
            var e = new AttendanceExemption();
            e.Id = RepoHelper.GetLong(rd, "Id");
            e.MemberId = RepoHelper.GetLong(rd, "MemberId");
            e.StartMonth = RepoHelper.GetStrNonNull(rd, "StartMonth");
            e.EndMonth = RepoHelper.GetStr(rd, "EndMonth");
            e.Reason = RepoHelper.GetStrNonNull(rd, "Reason");
            e.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            e.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            return e;
        }
    }
}
