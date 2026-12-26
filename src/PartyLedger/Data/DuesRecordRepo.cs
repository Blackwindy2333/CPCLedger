using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Globalization;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Data
{
    /// <summary>党费收缴记录仓储（每人每月一条，唯一约束 MemberId + YearMonth）。</summary>
    public class DuesRecordRepo
    {
        private const string SelectSql =
            "SELECT d.Id, d.MemberId, d.YearMonth, d.Amount, d.IsPaid, d.IsSlash, d.CreatedAt, d.UpdatedAt, COALESCE(m.Name, '') AS MemberName " +
            "FROM DuesRecord d LEFT JOIN Member m ON m.Id = d.MemberId ";

        private readonly DbContext _db;

        public DuesRecordRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>某月（yyyy-MM）全部党费记录，LEFT JOIN Member 填 MemberName。</summary>
        public List<DuesRecord> GetByMonth(string ym)
        {
            var list = new List<DuesRecord>();
            string month = (ym ?? "").Trim();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE d.YearMonth=@ym ORDER BY m.Name ASC, d.MemberId ASC, d.Id ASC;", conn))
            {
                cmd.Param("@ym", month);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadDues(rd));
                }
            }
            return list;
        }

        /// <summary>某年（yyyy-01 ～ yyyy-12）全部党费记录，按月份、姓名升序。</summary>
        public List<DuesRecord> GetByYear(int year)
        {
            var list = new List<DuesRecord>();
            string y1 = year.ToString("0000", CultureInfo.InvariantCulture) + "-01";
            string y2 = year.ToString("0000", CultureInfo.InvariantCulture) + "-12";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE d.YearMonth >= @y1 AND d.YearMonth <= @y2 ORDER BY d.YearMonth ASC, m.Name ASC, d.MemberId ASC, d.Id ASC;", conn))
            {
                cmd.Param("@y1", y1);
                cmd.Param("@y2", y2);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadDues(rd));
                }
            }
            return list;
        }

        /// <summary>某党员全部党费记录（年份月份升序）。</summary>
        public List<DuesRecord> GetByMember(long memberId)
        {
            var list = new List<DuesRecord>();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE d.MemberId=@memberId ORDER BY d.YearMonth ASC, d.Id ASC;", conn))
            {
                cmd.Param("@memberId", memberId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadDues(rd));
                }
            }
            return list;
        }

        /// <summary>取某党员某月的唯一记录，不存在返回 null。</summary>
        public DuesRecord GetOne(long memberId, string ym)
        {
            string month = (ym ?? "").Trim();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE d.MemberId=@memberId AND d.YearMonth=@ym ORDER BY d.Id ASC LIMIT 1;", conn))
            {
                cmd.Param("@memberId", memberId);
                cmd.Param("@ym", month);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadDues(rd) : null;
                }
            }
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>
        /// 新增或更新某党员某月的党费记录（使用调用方连接 / 事务）。
        /// 规范化：IsSlash=true 时强制 Amount=null、IsPaid=false（否则 IsPaid 重置为 false）；
        /// 不斜杠且 Amount 非空时 IsPaid=Amount 是否已缴由调用方决定，这里只存 IsPaid 标志。
        /// 时间戳：CreatedAt 为空时补 now（更新时不改已有 CreatedAt），UpdatedAt 一律刷 now。
        /// </summary>
        public void Upsert(SQLiteConnection conn, SQLiteTransaction tx, DuesRecord r)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (r == null) throw new ArgumentNullException("r");

            r.YearMonth = RepoHelper.TrimToEmpty(r.YearMonth);
            if (r.IsSlash)
            {
                r.Amount = null;
                r.IsPaid = false;
            }
            else
            {
                if (r.Amount.HasValue && r.Amount.Value < 0m)
                    throw new BusinessException("党费金额不能为负数。");
            }
            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(r.CreatedAt)) r.CreatedAt = now;
            r.UpdatedAt = now;

            int rows;
            const string upd =
                "UPDATE DuesRecord SET Amount=@Amount, IsPaid=@IsPaid, IsSlash=@IsSlash, UpdatedAt=@UpdatedAt " +
                "WHERE MemberId=@MemberId AND YearMonth=@YearMonth;";
            using (var cmd = new SQLiteCommand(upd, conn, tx))
            {
                BindDuesParams(cmd, r);
                rows = cmd.ExecuteNonQuery();
            }

            if (rows == 0)
            {
                const string ins =
                    "INSERT INTO DuesRecord(MemberId, YearMonth, Amount, IsPaid, IsSlash, CreatedAt, UpdatedAt) " +
                    "VALUES(@MemberId, @YearMonth, @Amount, @IsPaid, @IsSlash, @CreatedAt, @UpdatedAt);";
                using (var cmd = new SQLiteCommand(ins, conn, tx))
                {
                    BindDuesParams(cmd, r);
                    cmd.Param("@CreatedAt", r.CreatedAt ?? now);
                    cmd.ExecuteNonQuery();
                }
                r.Id = RepoHelper.LastInsertRowId(conn, tx);
            }
        }

        /// <summary>删除某党员某月的党费记录（使用调用方连接 / 事务）。</summary>
        public void DeleteByMemberMonth(SQLiteConnection conn, SQLiteTransaction tx, long memberId, string ym)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            using (var cmd = new SQLiteCommand("DELETE FROM DuesRecord WHERE MemberId=@memberId AND YearMonth=@ym;", conn, tx))
            {
                cmd.Param("@memberId", memberId);
                cmd.Param("@ym", (ym ?? "").Trim());
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版）

        public void Upsert(DuesRecord r)
        {
            if (r == null) throw new ArgumentNullException("r");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Upsert(conn, tx, r);
            });
        }

        public void DeleteByMemberMonth(long memberId, string ym)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                DeleteByMemberMonth(conn, tx, memberId, ym);
            });
        }

        // ------------------------------------------------------------------ 内部

        private static void BindDuesParams(SQLiteCommand cmd, DuesRecord r)
        {
            cmd.Param("@MemberId", r.MemberId);
            cmd.Param("@YearMonth", r.YearMonth ?? "");
            cmd.Param("@Amount", MoneyHelper.ToDbExactNullable(r.Amount));
            cmd.Param("@IsPaid", r.IsPaid ? 1 : 0);
            cmd.Param("@IsSlash", r.IsSlash ? 1 : 0);
            cmd.Param("@UpdatedAt", r.UpdatedAt ?? "");
        }

        internal static DuesRecord ReadDues(SQLiteDataReader rd)
        {
            var r = new DuesRecord();
            r.Id = RepoHelper.GetLong(rd, "Id");
            r.MemberId = RepoHelper.GetLong(rd, "MemberId");
            r.YearMonth = RepoHelper.GetStrNonNull(rd, "YearMonth");
            r.Amount = RepoHelper.GetDecN(rd, "Amount");
            r.IsPaid = RepoHelper.GetBool(rd, "IsPaid");
            r.IsSlash = RepoHelper.GetBool(rd, "IsSlash");
            r.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            r.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            r.MemberName = RepoHelper.GetStrNonNull(rd, "MemberName");
            return r;
        }
    }
}
