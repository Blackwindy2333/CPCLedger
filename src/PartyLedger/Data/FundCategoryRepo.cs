using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Data
{
    /// <summary>收支分类仓储（按账别 + 收支方向分组；内置分类不可删除，已引用分类不可删除只能停用）。</summary>
    public class FundCategoryRepo
    {
        private const string SelectSql =
            "SELECT c.Id, c.FundType, c.Name, c.Direction, c.SortOrder, c.IsBuiltin, c.IsActive, c.Remark, " +
            "(SELECT COUNT(*) FROM FundTransaction t WHERE t.CategoryId = c.Id) AS UsedCount " +
            "FROM FundCategory c ";

        private readonly DbContext _db;

        public FundCategoryRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>
        /// 分类列表。fundType / direction 为 null 或空表示不限；onlyActive=true 只返回启用的分类。
        /// 已填 UsedCount（该分类被流水引用的笔数）。按 FundType, Direction, SortOrder, Id 升序。
        /// </summary>
        public List<FundCategory> GetAll(string fundType = null, string direction = null, bool onlyActive = false)
        {
            var list = new List<FundCategory>();
            var sb = new StringBuilder();
            sb.Append(SelectSql).Append("WHERE 1=1");
            using (var conn = _db.Open())
            using (var cmd = conn.CreateCommand())
            {
                string ft = (fundType ?? "").Trim();
                if (ft.Length > 0)
                {
                    sb.Append(" AND c.FundType=@fundType");
                    cmd.Param("@fundType", ft);
                }
                string dir = (direction ?? "").Trim();
                if (dir.Length > 0)
                {
                    sb.Append(" AND c.Direction=@direction");
                    cmd.Param("@direction", dir);
                }
                if (onlyActive) sb.Append(" AND c.IsActive=1");
                sb.Append(" ORDER BY c.FundType ASC, c.Direction ASC, c.SortOrder ASC, c.Id ASC;");
                cmd.CommandText = sb.ToString();
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read()) list.Add(ReadCategory(rd));
                }
            }
            return list;
        }

        public FundCategory GetById(long id)
        {
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(SelectSql + "WHERE c.Id=@id;", conn))
            {
                cmd.Param("@id", id);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadCategory(rd) : null;
                }
            }
        }

        /// <summary>同账别 + 同方向下是否已存在同名分类（排除 excludeId；新增时传 null / 0）。</summary>
        public bool NameExists(string fundType, string direction, string name, long? excludeId = null)
        {
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM FundCategory WHERE FundType=@ft AND Direction=@dir AND Name=@name AND Id<>@excludeId;", conn))
            {
                cmd.Param("@ft", (fundType ?? "").Trim());
                cmd.Param("@dir", (direction ?? "").Trim());
                cmd.Param("@name", (name ?? "").Trim());
                cmd.Param("@excludeId", excludeId.HasValue ? (object)excludeId.Value : 0L);
                object v = cmd.ExecuteScalar();
                return v != null && v != DBNull.Value && Convert.ToInt32(v) > 0;
            }
        }

        /// <summary>该分类被 FundTransaction 引用的笔数。</summary>
        public int GetReferenceCount(long categoryId)
        {
            using (var conn = _db.Open())
            {
                return RepoHelper.Count(conn, null, "SELECT COUNT(*) FROM FundTransaction WHERE CategoryId=@id;", "@id", categoryId);
            }
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>新增分类（使用调用方连接 / 事务），返回 int 新 Id 并回填 c.Id。同账别+方向+名称重名抛 BusinessException。</summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, FundCategory c)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (c == null) throw new ArgumentNullException("c");
            NormalizeForWrite(c);

            const string sql =
                "INSERT INTO FundCategory(FundType, Name, Direction, SortOrder, IsBuiltin, IsActive, Remark) " +
                "VALUES(@FundType, @Name, @Direction, @SortOrder, @IsBuiltin, @IsActive, @Remark);";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    cmd.Param("@FundType", c.FundType ?? "");
                    cmd.Param("@Name", c.Name ?? "");
                    cmd.Param("@Direction", c.Direction ?? "");
                    cmd.Param("@SortOrder", c.SortOrder);
                    cmd.Param("@IsBuiltin", c.IsBuiltin ? 1 : 0);
                    cmd.Param("@IsActive", c.IsActive ? 1 : 0);
                    cmd.Param("@Remark", c.Remark ?? "");
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "FundCategory.")) throw BuildDuplicateNameException(c.Name, ex);
                throw;
            }
            long id = RepoHelper.LastInsertRowId(conn, tx);
            c.Id = id;
            return (int)id;
        }

        /// <summary>
        /// 更新分类（使用调用方连接 / 事务；不改 IsBuiltin）。
        /// 改名后在同一事务内同步更新该分类下全部流水的 CategoryNameSnapshot（不修改流水 UpdatedAt）。
        /// 同账别+方向+名称重名抛 BusinessException。
        /// </summary>
        public void Update(SQLiteConnection conn, SQLiteTransaction tx, FundCategory c)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (c == null) throw new ArgumentNullException("c");
            NormalizeForWrite(c);

            const string sql =
                "UPDATE FundCategory SET FundType=@FundType, Name=@Name, Direction=@Direction, SortOrder=@SortOrder, " +
                "Remark=@Remark, IsActive=@IsActive WHERE Id=@Id;";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    cmd.Param("@Id", c.Id);
                    cmd.Param("@FundType", c.FundType ?? "");
                    cmd.Param("@Name", c.Name ?? "");
                    cmd.Param("@Direction", c.Direction ?? "");
                    cmd.Param("@SortOrder", c.SortOrder);
                    cmd.Param("@Remark", c.Remark ?? "");
                    cmd.Param("@IsActive", c.IsActive ? 1 : 0);
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "FundCategory.")) throw BuildDuplicateNameException(c.Name, ex);
                throw;
            }

            // 分类改名：流水保存的是快照名称，必须在同一事务内同步，保证历史流水显示当前分类名。
            using (var cmd = new SQLiteCommand("UPDATE FundTransaction SET CategoryNameSnapshot=@n WHERE CategoryId=@id;", conn, tx))
            {
                cmd.Param("@n", c.Name ?? "");
                cmd.Param("@id", c.Id);
                cmd.ExecuteNonQuery();
            }
        }

        /// <summary>启用 / 停用分类（使用调用方连接 / 事务）。</summary>
        public void SetActive(SQLiteConnection conn, SQLiteTransaction tx, long id, bool active)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            using (var cmd = new SQLiteCommand("UPDATE FundCategory SET IsActive=@active WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@active", active ? 1 : 0);
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        /// <summary>
        /// 删除分类（使用调用方连接 / 事务）：不存在、内置、已被流水引用时均抛 BusinessException（引导改用停用）。
        /// </summary>
        public void DeleteIfUnused(SQLiteConnection conn, SQLiteTransaction tx, long id)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            bool isBuiltin = false;
            string name = null;
            using (var cmd = new SQLiteCommand("SELECT IsBuiltin, Name FROM FundCategory WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                using (var rd = cmd.ExecuteReader())
                {
                    if (!rd.Read())
                        throw new BusinessException("收支分类不存在或已被删除，请刷新后重试。");
                    isBuiltin = RepoHelper.GetBool(rd, "IsBuiltin");
                    name = RepoHelper.GetStrNonNull(rd, "Name");
                }
            }
            if (isBuiltin)
                throw new BusinessException("内置收支分类「" + name + "」不可删除；如不再使用可改为停用。");

            int used = RepoHelper.Count(conn, tx, "SELECT COUNT(*) FROM FundTransaction WHERE CategoryId=@id;", "@id", id);
            if (used > 0)
                throw new BusinessException("收支分类「" + name + "」已被 " + used + " 笔收支流水引用，不能删除；如不再使用，可改为停用。");

            using (var cmd = new SQLiteCommand("DELETE FROM FundCategory WHERE Id=@id;", conn, tx))
            {
                cmd.Param("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版）

        public int Insert(FundCategory c)
        {
            if (c == null) throw new ArgumentNullException("c");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, c);
            });
        }

        public void Update(FundCategory c)
        {
            if (c == null) throw new ArgumentNullException("c");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Update(conn, tx, c);
            });
        }

        public void SetActive(long id, bool active)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                SetActive(conn, tx, id, active);
            });
        }

        public void DeleteIfUnused(long id)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                DeleteIfUnused(conn, tx, id);
            });
        }

        // ------------------------------------------------------------------ 内部

        private static void NormalizeForWrite(FundCategory c)
        {
            c.FundType = RepoHelper.TrimToEmpty(c.FundType);
            c.Name = RepoHelper.TrimToEmpty(c.Name);
            c.Direction = RepoHelper.TrimToEmpty(c.Direction);
            c.Remark = RepoHelper.TrimToEmpty(c.Remark);
        }

        private static BusinessException BuildDuplicateNameException(string name, Exception inner)
        {
            return new BusinessException("同一账别与收支方向下已存在名为「" + (name ?? "") + "」的分类，请更换名称。", inner);
        }

        internal static FundCategory ReadCategory(SQLiteDataReader rd)
        {
            var c = new FundCategory();
            c.Id = RepoHelper.GetLong(rd, "Id");
            c.FundType = RepoHelper.GetStrNonNull(rd, "FundType");
            c.Name = RepoHelper.GetStrNonNull(rd, "Name");
            c.Direction = RepoHelper.GetStrNonNull(rd, "Direction");
            c.SortOrder = RepoHelper.GetInt(rd, "SortOrder");
            c.IsBuiltin = RepoHelper.GetBool(rd, "IsBuiltin");
            c.IsActive = RepoHelper.GetBool(rd, "IsActive");
            c.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            c.UsedCount = RepoHelper.GetInt(rd, "UsedCount");
            return c;
        }
    }
}
