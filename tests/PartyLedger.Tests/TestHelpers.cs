using System;
using System.IO;
using System.Threading;
using PartyLedger.Core;

namespace PartyLedger.Tests
{
    /// <summary>每个测试独立临时根目录 + 全新初始化数据库；结束后清理路径覆盖、连接与目录。</summary>
    public sealed class TestEnv : IDisposable
    {
        public string TempDir { get; private set; }
        public DbContext Db { get; private set; }

        public TestEnv()
        {
            TempDir = Path.Combine(Path.GetTempPath(), "PartyLedgerTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(TempDir);
            AppPaths.OverrideBaseDirectoryForTests(TempDir);
            AppServices.ResetForTests();
            AppPaths.EnsureDirectories();
            Db = new DbContext();
            DatabaseInitializer.EnsureCreated(Db);
            AppServices.ResetForTests();
        }

        public void Dispose()
        {
            AppServices.ResetForTests();
            AppPaths.OverrideBaseDirectoryForTests(null);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            try { if (Directory.Exists(TempDir)) Directory.Delete(TempDir, true); }
            catch { }
        }
    }

    public static class TestHelpers
    {
        /// <summary>在独立 STA 线程执行 UI/STA 代码，异常原样上抛。</summary>
        public static void RunInSta(Action action, int timeoutMs = 120000)
        {
            Exception captured = null;
            var t = new Thread(() =>
            {
                try { action(); }
                catch (Exception ex) { captured = ex; }
            });
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
            if (!t.Join(timeoutMs))
                throw new TimeoutException("STA UI 测试超时（检查是否误调用了阻塞的 ShowDialog）。");
            if (captured != null) throw new Exception("STA 测试内部异常：" + captured.Message, captured);
        }
    }
}
