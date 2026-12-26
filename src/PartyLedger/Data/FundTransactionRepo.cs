using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Data
{
    /// <summary>收支流水仓储。金额用 decimal 在 C# 侧累算；读出的流水一并带出当前分类名与关联活动标题。</summary>
    public class FundTransactionRepo
    {
        private const string SelectSql =
            "SELECT t.Id, t.FundType, t.BizDate, t.Direction, t.CategoryId, t.CategoryNameSnapshot, t.Summary, t.Amount, " +
            "t.VoucherNo, t.HandlerName, t.ApproverName, t.PayMethod, t.VoucherCount, t.ActivityId, t.Remark, t.CreatedAt, t.UpdatedAt, " +
            "COALESCE(c.Name, t.CategoryNameSnapshot, '') AS CategoryName, " +
            "COALESCE(a.Title, '') AS ActivityTitle " +
            "FROM FundTransaction t " +
            "LEFT JOIN FundCategory c ON c.Id = t.CategoryId " +
            "LEFT JOIN Activity a ON a.Id = t.ActivityId ";

        private readonly DbContext _db;

        public FundTransactionRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>
        /// 收支流水筛选查询。fundTypeOrNull 为 null/空查全部账别；from / to 含首尾两日（按 BizDate）；
        /// direction 为 In / Out（其它值不筛选）；categoryId 为 >0 时才按分类筛选（null / 0 不限）；
        /// keyword 匹配摘要、凭证号、经办人；sortAsc=true 按 BizDate ASC, Id ASC（逐笔余额 / 导出必须用），false 倒序。
        /// </summary>
        public List<FundTransaction> GetAllFiltered(string fundTypeOrNull = null, DateTime? from = null, DateTime? to = null,
            string direction = null, long? categoryId = null, string keyword = null, bool sortAsc = false)
        {
            var list = new List<FundTransaction>();
            var sb = new StringBuilder(SelectSql).Append("WHERE 1=1");
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                string ft = (fundTypeOrNull ?? "").Trim();
                if (ft.Length > 0)
                {
                    sb.Append(" AND t.FundType=@fundType");
                    cmd.Param("@fundType", ft);
                }
                if (from.HasValue)
                {
                    sb.Append(" AND t.BizDate>=@from");
                    cmd.Param("@from", DateHelper.ToDb(from.Value.Date));
                }
                if (to.HasValue && to.Value.Year < 9999)
                {
                    sb.Append(" AND t.BizDate<@toNext");
                    cmd.Param("@toNext", DateHelper.ToDb(to.Value.Date.AddDays(1)));
                }
                else if (to.HasValue)
                {
                    sb.Append(" AND t.BizDate<=@to");
                    cmd.Param("@to", DateHelper.ToDb(to.Value.Date));
                }
                string dir = (direction ?? "").Trim();
                if (dir == FundDirections.In || dir == FundDirections.Out)
                {
                    sb.Append(" AND t.Direction=@direction");
                    cmd.Param("@direction", dir);
                }
                if (categoryId.HasValue && categoryId.Value > 0)
                {
                    sb.Append(" AND t.CategoryId=@categoryId");
                    cmd.Param("@categoryId", categoryId.Value);
                }
                string kw = (keyword ?? "").Trim();
                if (kw.Length > 0)
                {
                    sb.Append(" AND (t.Summary LIKE @kw ESCAPE '\\' OR t.VoucherNo LIKE @kw ESCAPE '\\' OR t.HandlerName LIKE @kw ESCAPE '\\')");
                    cmd.Param("@kw", RepoHelper.LikeContains(kw));
                }
                sb.Append(sortAsc ? " ORDER BY t.BizDate ASC, t.Id ASC;" : " ORDER BY t.BizDate DESC, t.Id DESC;");
                cmd.CommandText = sb.ToString();
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadTransaction(rd));
                }
            }
            return list;
        }

        /// <summary>某活动关联的全部流水（BizDate ASC, Id ASC）。</summary>
        public List<FundTransaction> GetByActivity(long activityId)
        {
            var list = new List<FundTransaction>();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE t.ActivityId=@id ORDER BY t.BizDate ASC, t.Id ASC;", conn))
            {
                cmd.Param("@id", activityId);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadTransaction(rd));
                }
            }
            return list;
        }

        /// <summary>
        /// 全部流水（BizDate ASC, Id ASC），供 C# decimal 累算期初 / 余额 / 历年结余。
        /// fundTypeOrNull 为 null/空返回全部账别。
        /// </summary>
        public List<FundTransaction> GetAllForBalance(string fundTypeOrNull = null)
        {
            var list = new List<FundTransaction>();
            string ft = (fundTypeOrNull ?? "").Trim();
            string sql = SelectSql + (ft.Length > 0 ? "WHERE t.FundType=@fundType " : "") + "ORDER BY t.BizDate ASC, t.Id ASC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            {
                if (ft.Length > 0) cmd.Param("@fundType", ft);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadTransaction(rd));
                }
            }
            return list;
        }

        public FundTransaction GetById(long id)
        {
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE t.Id=@id;", conn))
            {
                cmd.Param("@id", id);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadTransaction(rd) : null;
                }
            }
        }

        // ------------------------------------------------------------------ 写入（事务版，只用传入的 conn / tx）

        /// <summary>
        /// 新增流水（使用调用方连接 / 事务），返回 int 新 Id 并回填 t.Id / CreatedAt / UpdatedAt。
        /// 校验：分类必须存在且启用、账别与收支方向须与分类一致（为空时按分类自动补齐）、金额 > 0、凭证张数 >= 0。
        /// 若 t.CategoryNameSnapshot 为空则自动写入分类当前名称；ActivityId 非空时校验活动存在，<=0 视为 null。
        /// </summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, FundTransaction t)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (t == null) throw new ArgumentNullException("t");
            NormalizeForWrite(t);
            var cat = LoadCategory(conn, tx, t.CategoryId);
            ApplyAndValidate(conn, tx, t, cat, true);

            string now = RepoHelper.Now();
            if (string.IsNullOrEmpty(t.CreatedAt)) t.CreatedAt = now;
            t.UpdatedAt = now;

            const string sql =
                "INSERT INTO FundTransaction(FundType, BizDate, Direction, CategoryId, CategoryNameSnapshot, Summary, Amount, " +
                "VoucherNo, HandlerName, ApproverName, PayMethod, VoucherCount, ActivityId, Remark, CreatedAt, UpdatedAt) VALUES(" +
                "@FundType, @BizDate, @Direction, @CategoryId, @CategoryNameSnapshot, @Summary, @Amount, " +
                "@VoucherNo, @HandlerName, @ApproverName, @PayMethod, @VoucherCount, @ActivityId, @Remark, @CreatedAt, @UpdatedAt);";
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.Param("@FundType", t.FundType ?? "");
                cmd.Param("@BizDate", DateHelper.ToDb(t.BizDate));
                cmd.Param("@Direction", t.Direction ?? "");
                cmd.Param("@CategoryId", t.CategoryId);
                cmd.Param("@CategoryNameSnapshot", t.CategoryNameSnapshot ?? "");
                cmd.Param("@Summary", t.Summary ?? "");
                cmd.Param("@Amount", MoneyHelper.ToDbExact(t.Amount));
                cmd.Param("@VoucherNo", t.VoucherNo ?? "");
                cmd.Param("@HandlerName", t.HandlerName ?? "");
                cmd.Param("@ApproverName", t.ApproverName ?? "");
                cmd.Param("@PayMethod", t.PayMethod ?? "");
                cmd.Param("@VoucherCount", t.VoucherCount);
                cmd.Param("@ActivityId", t.ActivityId.HasValue ? (object)t.ActivityId.Value : null);
                cmd.Param("@Remark", t.Remark ?? "");
                cmd.Param("@CreatedAt", t.CreatedAt ?? "");
                cmd.Param("@UpdatedAt", t.UpdatedAt ?? "");
                cmd.ExecuteNonQuery();
            }
            long id = RepoHelper.LastInsertRowId(conn, tx);
            t.Id = id;
            return (int)id;
        }

        /// <summary>
        /// 更新流水（使用调用方连接 / 事务）。保留原 CreatedAt，UpdatedAt 刷新为当前时间；
        /// 校验同 Insert（不要求分类仍为启用状态，便于历史流水编辑）。
        /// </summary>
        public void Update(SQLiteConnection conn, SQLiteTransaction tx, FundTransaction t)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (t == null) throw new ArgumentNullException("t");
            NormalizeForWrite(t);
            var cat = LoadCategory(conn, tx, t.CategoryId);
            ApplyAndValidate(conn, tx, t, cat, false);

            t.UpdatedAt = RepoHelper.Now();
            const string sql =
                "UPDATE FundTransaction SET FundType=@FundType, BizDate=@BizDate, Direction=@Direction, CategoryId=@CategoryId, " +
                "CategoryNameSnapshot=@CategoryNameSnapshot, Summary=@Summary, Amount=@Amount, VoucherNo=@VoucherNo, " +
                "HandlerName=@HandlerName, ApproverName=@ApproverName, PayMethod=@PayMethod, VoucherCount=@VoucherCount, " +
                "ActivityId=@ActivityId, Remark=@Remark, UpdatedAt=@UpdatedAt WHERE Id=@Id;";
            using (var cmd = new SQLiteCommand(sql, conn, tx))
            {
                cmd.Param("@Id", t.Id);
                cmd.Param("@FundType", t.FundType ?? "");
                cmd.Param("@BizDate", DateHelper.ToDb(t.BizDate));
                cmd.Param("@Direction", t.Direction ?? "");
                cmd.Param("@CategoryId", t.CategoryId);
                cmd.Param("@CategoryNameSnapshot", t.CategoryNameSnapshot ?? "");
                cmd.Param("@Summary", t.Summary ?? "");
                cmd.Param("@Amount", MoneyHelper.ToDbExact(t.Amount));
                cmd.Param("@VoucherNo", t.VoucherNo ?? "");
                cmd.Param("@HandlerName", t.HandlerName ?? "");
                cmd.Param("@ApproverName", t.ApproverName ?? "");
                cmd.Param("@PayMethod", t.PayMethod ?? "");
                cmd.Param("@VoucherCount", t.VoucherCount);
                cmd.Param("@ActivityId", t.ActivityId.HasValue ? (object)t.ActivityId.Value : null);
                cmd.Param("@Remark", t.Remark ?? "");
                cmd.Param("@UpdatedAt", t.UpdatedAt ?? "");
                cmd.ExecuteNonQuery();
            }
        }

        /// <summary>删除一条流水（使用调用方连接 / 事务）。</summary>
        public void Delete(SQLiteConnection conn, SQLiteTransaction tx, long id)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            using (var cmd = new SQLiteCommand("DELETE FROM FundTransaction WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版，自开事务）

        public int Insert(FundTransaction t)
        {
            if (t == null) throw new ArgumentNullException("t");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, t);
            });
        }

        public void Update(FundTransaction t)
        {
            if (t == null) throw new ArgumentNullException("t");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Update(conn, tx, t);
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

        private sealed class CategoryInfo
        {
            public string Name;
            public string FundType;
            public string Direction;
            public bool IsActive;
        }

        private static CategoryInfo LoadCategory(SQLiteConnection conn, SQLiteTransaction tx, long categoryId)
        {
            if (categoryId <= 0)
                throw new BusinessException("请选择收支分类。");
            using (var cmd = new SQLiteCommand("SELECT Name, FundType, Direction, IsActive FROM FundCategory WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@id", categoryId);
                using (var rd = cmd.ExecuteReader())
                {
                    if (!rd.Read())
                        throw new BusinessException("所选收支分类不存在或已被删除，请重新选择。");
                    var c = new CategoryInfo();
                    c.Name = RepoHelper.GetStrNonNull(rd, "Name");
                    c.FundType = RepoHelper.GetStrNonNull(rd, "FundType");
                    c.Direction = RepoHelper.GetStrNonNull(rd, "Direction");
                    c.IsActive = RepoHelper.GetBool(rd, "IsActive");
                    return c;
                }
            }
        }

        private static void NormalizeForWrite(FundTransaction t)
        {
            t.FundType = RepoHelper.TrimToEmpty(t.FundType);
            t.Direction = RepoHelper.TrimToEmpty(t.Direction);
            t.CategoryNameSnapshot = RepoHelper.TrimToEmpty(t.CategoryNameSnapshot);
            t.Summary = RepoHelper.TrimToEmpty(t.Summary);
            t.VoucherNo = RepoHelper.TrimToEmpty(t.VoucherNo);
            t.HandlerName = RepoHelper.TrimToEmpty(t.HandlerName);
            t.ApproverName = RepoHelper.TrimToEmpty(t.ApproverName);
            t.PayMethod = RepoHelper.TrimToEmpty(t.PayMethod);
            t.Remark = RepoHelper.TrimToEmpty(t.Remark);
            if (t.ActivityId.HasValue && t.ActivityId.Value <= 0) t.ActivityId = null;
        }

        private static void ApplyAndValidate(SQLiteConnection conn, SQLiteTransaction tx, FundTransaction t, CategoryInfo cat, bool requireActive)
        {
            if (requireActive && !cat.IsActive)
                throw new BusinessException("所选收支分类「" + cat.Name + "」已停用，请重新选择。");

            // 账别 / 收支方向：未填则按分类补齐；填了但与分类不一致直接拒绝，避免跨账别串用分类。
            if (t.FundType.Length == 0) t.FundType = cat.FundType;
            else if (t.FundType != cat.FundType)
                throw new BusinessException("所选分类「" + cat.Name + "」属于「" + cat.FundType + "」，与当前账别「" + t.FundType + "」不一致，请重新选择。");

            if (t.Direction.Length == 0) t.Direction = cat.Direction;
            else if (t.Direction != cat.Direction)
                throw new BusinessException("所选分类「" + cat.Name + "」为" + EnumText.DirectionText(cat.Direction) + "分类，与当前收支方向不一致，请重新选择。");

            if (t.FundType != FundTypes.JG && t.FundType != FundTypes.DF)
                throw new BusinessException("账别无效，必须是「党建经费」或「党费」。");
            if (t.Direction != FundDirections.In && t.Direction != FundDirections.Out)
                throw new BusinessException("收支方向无效，必须是收入或支出。");

            if (t.BizDate == DateTime.MinValue)
                throw new BusinessException("业务日期不能为空，请重新选择。");
            if (t.BizDate.Year < 1900 || t.BizDate.Year > 2100)
                throw new BusinessException("业务日期超出合理范围，请核对。");

            if (t.Amount <= 0m)
                throw new BusinessException("金额必须大于 0。");
            if (t.VoucherCount < 0)
                throw new BusinessException("凭证张数不能为负数。");

            // 分类名称快照为空时用当前分类名兜底（改名同步由 FundCategoryRepo.Update 负责）。
            if (t.CategoryNameSnapshot.Length == 0) t.CategoryNameSnapshot = cat.Name;
            // 让调用方手里的对象与 GetById 的读出一致（CategoryName 取分类当前名称）。
            t.CategoryName = cat.Name;

            if (t.ActivityId.HasValue)
            {
                int exists = RepoHelper.Count(conn, tx, "SELECT COUNT(*) FROM Activity WHERE Id=@id;", "@id", t.ActivityId.Value);
                if (exists == 0)
                    throw new BusinessException("关联的活动不存在或已被删除，请刷新后重试。");
            }
        }

        private static FundTransaction ReadTransaction(SQLiteDataReader rd)
        {
            var t = new FundTransaction();
            t.Id = RepoHelper.GetLong(rd, "Id");
            t.FundType = RepoHelper.GetStrNonNull(rd, "FundType");
            t.BizDate = RepoHelper.GetDate(rd, "BizDate");
            t.Direction = RepoHelper.GetStrNonNull(rd, "Direction");
            t.CategoryId = RepoHelper.GetLong(rd, "CategoryId");
            t.CategoryNameSnapshot = RepoHelper.GetStrNonNull(rd, "CategoryNameSnapshot");
            t.Summary = RepoHelper.GetStrNonNull(rd, "Summary");
            t.Amount = RepoHelper.GetDec(rd, "Amount");
            t.VoucherNo = RepoHelper.GetStrNonNull(rd, "VoucherNo");
            t.HandlerName = RepoHelper.GetStrNonNull(rd, "HandlerName");
            t.ApproverName = RepoHelper.GetStrNonNull(rd, "ApproverName");
            t.PayMethod = RepoHelper.GetStrNonNull(rd, "PayMethod");
            t.VoucherCount = RepoHelper.GetInt(rd, "VoucherCount");
            t.ActivityId = RepoHelper.GetLongN(rd, "ActivityId");
            t.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            t.CreatedAt = RepoHelper.GetStrNonNull(rd, "CreatedAt");
            t.UpdatedAt = RepoHelper.GetStrNonNull(rd, "UpdatedAt");
            t.CategoryName = RepoHelper.GetStrNonNull(rd, "CategoryName");
            t.ActivityTitle = RepoHelper.GetStrNonNull(rd, "ActivityTitle");
            return t;
        }
    }
}
