using System;
using System.Data;
using System.Data.SQLite;

namespace PartyLedger.Core
{
    public class DbContext
    {
        public string ConnectionString
        {
            get
            {
                return "Data Source=" + AppPaths.DbFile + ";" +
                       "Version=3;" +
                       "Journal Mode=Delete;" +
                       "Synchronous=Full;" +
                       "Foreign Keys=True;" +
                       "Pooling=False;";
            }
        }

        public SQLiteConnection Open()
        {
            var conn = new SQLiteConnection(ConnectionString);
            conn.Open();
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "PRAGMA foreign_keys=ON;";
                cmd.ExecuteNonQuery();
            }
            return conn;
        }

        public void ExecuteInTransaction(Action<SQLiteConnection, SQLiteTransaction> action)
        {
            ExecuteInTransaction<object>(delegate(SQLiteConnection c, SQLiteTransaction t)
            {
                action(c, t);
                return null;
            });
        }

        public T ExecuteInTransaction<T>(Func<SQLiteConnection, SQLiteTransaction, T> func)
        {
            using (var conn = Open())
            using (var tx = conn.BeginTransaction(IsolationLevel.Serializable))
            {
                try
                {
                    T result = func(conn, tx);
                    tx.Commit();
                    return result;
                }
                catch
                {
                    try { tx.Rollback(); } catch { }
                    throw;
                }
            }
        }
    }
}
