using System;
using System.Collections.Generic;
using System.Data.SQLite;
using PartyLedger.Core;
using PartyLedger.Models;

namespace PartyLedger.Data
{
    /// <summary>活动类型字典仓储（内置 9 类 + 用户自定义类型）。</summary>
    public class ActivityTypeDictRepo
    {
        private const string SelectCols =
            "TypeCode, TypeName, DefaultCountAsOrgLife, IsBuiltin, IsActive, SortOrder, Remark";

        private readonly DbContext _db;

        public ActivityTypeDictRepo(DbContext db = null)
        {
            _db = db ?? new DbContext();
        }

        // ------------------------------------------------------------------ 读取

        /// <summary>类型列表；onlyActive=true（默认）只返回启用的类型。按 SortOrder, TypeCode 升序。</summary>
        public List<ActivityTypeDict> GetAll(bool onlyActive = true)
        {
            var list = new List<ActivityTypeDict>();
            string sql = "SELECT " + SelectCols + " FROM ActivityTypeDict" +
                         (onlyActive ? " WHERE IsActive=1" : "") +
                         " ORDER BY SortOrder ASC, TypeCode ASC;";
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand(sql, conn))
            using (var rd = cmd.ExecuteReader())
            {
                while (rd.Read()) list.Add(ReadDict(rd));
            }
            return list;
        }

        public ActivityTypeDict GetByCode(string typeCode)
        {
            string code = (typeCode ?? "").Trim();
            if (code.Length == 0) return null;
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT " + SelectCols + " FROM ActivityTypeDict WHERE TypeCode=@code;", conn))
            {
                cmd.Param("@code", code);
                using (var rd = cmd.ExecuteReader())
                {
                    return rd.Read() ? ReadDict(rd) : null;
                }
            }
        }

        /// <summary>同 typeName（Trim 后精确比较）是否已被其它类型使用（排除 excludeTypeCode；新增时传 null）。</summary>
        public bool NameExists(string name, string excludeTypeCode)
        {
            string n = (name ?? "").Trim();
            using (var conn = _db.Open())
            using (var cmd = new SQLiteCommand("SELECT COUNT(*) FROM ActivityTypeDict WHERE TypeName=@name AND TypeCode<>@excludeCode;", conn))
            {
                cmd.Param("@name", n);
                cmd.Param("@excludeCode", (excludeTypeCode ?? "").Trim());
                object v = cmd.ExecuteScalar();
                return v != null && v != DBNull.Value && Convert.ToInt32(v) > 0;
            }
        }

        // ------------------------------------------------------------------ 写入（事务版）

        /// <summary>新增自定义类型（使用调用方连接 / 事务）。TypeCode / TypeName 重复抛 BusinessException。</summary>
        public int Insert(SQLiteConnection conn, SQLiteTransaction tx, ActivityTypeDict d)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (d == null) throw new ArgumentNullException("d");
            NormalizeForWrite(d);

            const string sql =
                "INSERT INTO ActivityTypeDict(TypeCode, TypeName, DefaultCountAsOrgLife, IsBuiltin, IsActive, SortOrder, Remark) " +
                "VALUES(@TypeCode, @TypeName, @DefaultCountAsOrgLife, @IsBuiltin, @IsActive, @SortOrder, @Remark);";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    cmd.Param("@TypeCode", d.TypeCode ?? "");
                    cmd.Param("@TypeName", d.TypeName ?? "");
                    cmd.Param("@DefaultCountAsOrgLife", d.DefaultCountAsOrgLife ? 1 : 0);
                    cmd.Param("@IsBuiltin", d.IsBuiltin ? 1 : 0);
                    cmd.Param("@IsActive", d.IsActive ? 1 : 0);
                    cmd.Param("@SortOrder", d.SortOrder);
                    cmd.Param("@Remark", d.Remark ?? "");
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "ActivityTypeDict.TypeCode"))
                    throw new BusinessException("类型编码「" + d.TypeCode + "」已存在，请更换。", ex);
                if (RepoHelper.IsUniqueViolation(ex, "ActivityTypeDict.TypeName"))
                    throw new BusinessException("类型名称「" + d.TypeName + "」已存在，请更换。", ex);
                throw;
            }
            return 1;
        }

        /// <summary>更新类型（不使用 IsBuiltin 字段；TypeCode 作为定位键不可改）。</summary>
        public void Update(SQLiteConnection conn, SQLiteTransaction tx, ActivityTypeDict d)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            if (d == null) throw new ArgumentNullException("d");
            NormalizeForWrite(d);

            const string sql =
                "UPDATE ActivityTypeDict SET TypeName=@TypeName, DefaultCountAsOrgLife=@DefaultCountAsOrgLife, IsActive=@IsActive, " +
                "SortOrder=@SortOrder, Remark=@Remark WHERE TypeCode=@TypeCode;";
            try
            {
                using (var cmd = new SQLiteCommand(sql, conn, tx))
                {
                    cmd.Param("@TypeCode", d.TypeCode ?? "");
                    cmd.Param("@TypeName", d.TypeName ?? "");
                    cmd.Param("@DefaultCountAsOrgLife", d.DefaultCountAsOrgLife ? 1 : 0);
                    cmd.Param("@IsActive", d.IsActive ? 1 : 0);
                    cmd.Param("@SortOrder", d.SortOrder);
                    cmd.Param("@Remark", d.Remark ?? "");
                    cmd.ExecuteNonQuery();
                }
            }
            catch (SQLiteException ex)
            {
                if (RepoHelper.IsUniqueViolation(ex, "ActivityTypeDict.TypeName"))
                    throw new BusinessException("类型名称「" + d.TypeName + "」已存在，请更换。", ex);
                throw;
            }
        }

        /// <summary>启用 / 停用（使用调用方连接 / 事务）。</summary>
        public void SetActive(SQLiteConnection conn, SQLiteTransaction tx, string typeCode, bool active)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            using (var cmd = new SQLiteCommand("UPDATE ActivityTypeDict SET IsActive=@active WHERE TypeCode=@code;", conn, tx))
            {
                cmd.Param("@active", active ? 1 : 0);
                cmd.Param("@code", (typeCode ?? "").Trim());
                cmd.ExecuteNonQuery();
            }
        }

        /// <summary>
        /// 删除自定义类型（使用调用方连接 / 事务）：内置类型禁止删除；已被 Activity 引用时抛 BusinessException 提示改为停用。
        /// </summary>
        public void DeleteIfUnused(SQLiteConnection conn, SQLiteTransaction tx, string typeCode)
        {
            if (conn == null) throw new ArgumentNullException("conn");
            string code = (typeCode ?? "").Trim();
            bool isBuiltin = false;
            string name = null;
            using (var cmd = new SQLiteCommand("SELECT IsBuiltin, TypeName FROM ActivityTypeDict WHERE TypeCode=@code;", conn, tx))
            {
                cmd.Param("@code", code);
                using (var rd = cmd.ExecuteReader())
                {
                    if (!rd.Read())
                        throw new BusinessException("活动类型不存在或已被删除，请刷新后重试。");
                    isBuiltin = RepoHelper.GetBool(rd, "IsBuiltin");
                    name = RepoHelper.GetStrNonNull(rd, "TypeName");
                }
            }
            if (isBuiltin)
                throw new BusinessException("内置活动类型「" + name + "」不可删除；如不再使用可改为停用。");

            int used = RepoHelper.Count(conn, tx, "SELECT COUNT(*) FROM Activity WHERE TypeCode=@code;", "@code", code);
            if (used > 0)
                throw new BusinessException("活动类型「" + name + "」已被 " + used + " 条活动记录使用，不能删除；如不再使用可改为停用。");

            using (var cmd = new SQLiteCommand("DELETE FROM ActivityTypeDict WHERE TypeCode=@code;", conn, tx))
            {
                cmd.Param("@code", code);
                cmd.ExecuteNonQuery();
            }
        }

        // ------------------------------------------------------------------ 写入（独立版）

        public int Insert(ActivityTypeDict d)
        {
            if (d == null) throw new ArgumentNullException("d");
            return _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                return Insert(conn, tx, d);
            });
        }

        public void Update(ActivityTypeDict d)
        {
            if (d == null) throw new ArgumentNullException("d");
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                Update(conn, tx, d);
            });
        }

        public void SetActive(string typeCode, bool active)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                SetActive(conn, tx, typeCode, active);
            });
        }

        public void DeleteIfUnused(string typeCode)
        {
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                DeleteIfUnused(conn, tx, typeCode);
            });
        }

        // ------------------------------------------------------------------ 内部

        private static void NormalizeForWrite(ActivityTypeDict d)
        {
            d.TypeCode = RepoHelper.TrimToEmpty(d.TypeCode);
            d.TypeName = RepoHelper.TrimToEmpty(d.TypeName);
            d.Remark = RepoHelper.TrimToEmpty(d.Remark);
        }

        internal static ActivityTypeDict ReadDict(SQLiteDataReader rd)
        {
            var d = new ActivityTypeDict();
            d.TypeCode = RepoHelper.GetStrNonNull(rd, "TypeCode");
            d.TypeName = RepoHelper.GetStrNonNull(rd, "TypeName");
            d.DefaultCountAsOrgLife = RepoHelper.GetBool(rd, "DefaultCountAsOrgLife");
            d.IsBuiltin = RepoHelper.GetBool(rd, "IsBuiltin");
            d.IsActive = RepoHelper.GetBool(rd, "IsActive");
            d.SortOrder = RepoHelper.GetInt(rd, "SortOrder");
            d.Remark = RepoHelper.GetStrNonNull(rd, "Remark");
            return d;
        }
    }
}
