using System;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using PartyLedger.Core;
using PartyLedger.Services;
using PartyLedger.UI;

namespace PartyLedger
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            int exitCode = 0;
            try
            {
                Logger.LogStartupInfo();
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                Application.ThreadException += OnThreadException;
                AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;

                try
                {
                    AppPaths.EnsureDirectories();
                }
                catch (Exception ex)
                {
                    Logger.Fatal(ex, "初始化数据目录失败");
                    MessageBox.Show("无法创建数据目录，软件不能启动。\n" + ex.Message + "\n\n目录：" + AppPaths.BaseDir,
                        "启动失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    exitCode = 1;
                    return;
                }

                bool dbExistedBeforeStartup = File.Exists(AppPaths.DatabaseFile);
                try
                {
                    DatabaseInitializer.EnsureCreated();
                }
                catch (Exception ex)
                {
                    Logger.Fatal(ex, "初始化数据库失败");
                    MessageBox.Show("数据库初始化失败，软件不能启动。\n" + ex.Message +
                        "\n\n为避免数据损坏，请先备份 Data 目录后联系管理员。",
                        "启动失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    exitCode = 1;
                    return;
                }

                var settings = AppServices.Settings;
                try
                {
                    LogCleanupService.Cleanup(settings);
                }
                catch (Exception ex)
                {
                    Logger.Warn("启动日志清理失败：" + ex.Message);
                }

                try
                {
                    var backup = new BackupService(settings);
                    backup.AutoBackupOnStartup(dbExistedBeforeStartup);
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "启动自动备份失败");
                    MessageBox.Show("启动自动备份失败（不影响本次使用）：\n" + ex.Message +
                        "\n\n可稍后在“设置与备份”中手动备份。", "备份提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                // 启动密码必须在创建主窗体之前验证；验证未通过绝不进入主界面。
                var passwordService = AppServices.Passwords;
                if (passwordService.IsEnabled)
                {
                    using (var login = new LoginForm(passwordService))
                    {
                        if (login.ShowDialog() != DialogResult.OK)
                        {
                            Logger.Info("未通过密码验证取消启动");
                            return;
                        }
                    }
                }

                Application.Run(new MainForm());
                Logger.Info("党员台账管理系统正常退出");
            }
            catch (Exception ex)
            {
                Logger.Fatal(ex, "启动或运行主循环发生未处理异常");
                try
                {
                    MessageBox.Show("软件发生错误，已记录日志。\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch { }
                exitCode = 1;
            }
            finally
            {
                try { NLog.LogManager.Shutdown(); } catch { }
            }
            if (exitCode != 0) Environment.ExitCode = exitCode;
        }

        private static void OnThreadException(object sender, ThreadExceptionEventArgs e)
        {
            HandleUnhandled(e.Exception, "界面线程未处理异常");
        }

        private static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            HandleUnhandled(e.ExceptionObject as Exception, "应用程序域未处理异常");
        }

        private static void HandleUnhandled(Exception ex, string context)
        {
            if (ex == null) ex = new Exception("未知异常");
            Logger.Fatal(ex, context);
            try
            {
                MessageBox.Show("软件遇到未处理的错误，已记录到日志文件。\n" + ex.Message +
                    "\n\n如问题反复出现，请备份 Data 目录后联系管理员。", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch { }
        }
    }
}
