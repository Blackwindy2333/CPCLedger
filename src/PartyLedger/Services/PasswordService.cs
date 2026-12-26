using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using PartyLedger.Core;
using PartyLedger.Data;

namespace PartyLedger.Services
{
    /// <summary>
    /// 启动密码服务：PBKDF2（Rfc2898DeriveBytes，20000 次迭代，16 字节随机盐，32 字节哈希），
    /// 常量时间比较；设置项 PasswordEnabled / PasswordSalt / PasswordHash / PasswordIterations。
    /// 库中只保存盐与哈希，绝不保存明文密码。
    /// </summary>
    public class PasswordService
    {
        private const int DefaultIterations = 20000;
        private const int SaltBytes = 16;
        private const int HashBytes = 32;

        private readonly SettingsService _settings;

        /// <summary>计划规定的主构造函数：直接注入 SettingsService。</summary>
        public PasswordService(SettingsService settings)
        {
            _settings = settings ?? new SettingsService();
        }

        /// <summary>便捷构造函数：AppServices 可用 new PasswordService(Db) 直接创建。</summary>
        public PasswordService(DbContext db)
            : this(new SettingsService(db ?? new DbContext()))
        {
        }

        public bool IsEnabled { get { return _settings.GetBool("PasswordEnabled", false); } }

        /// <summary>未启用时任何输入都通过（启动不弹门控）；启用后用常量时间比较校验 PBKDF2 哈希。</summary>
        public bool Verify(string inputPassword)
        {
            if (!IsEnabled) return true;
            string saltB64 = _settings.GetString("PasswordSalt", "");
            string hashB64 = _settings.GetString("PasswordHash", "");
            if (string.IsNullOrEmpty(saltB64) || string.IsNullOrEmpty(hashB64)) return false;
            byte[] salt;
            byte[] expected;
            try
            {
                salt = Convert.FromBase64String(saltB64);
                expected = Convert.FromBase64String(hashB64);
            }
            catch (FormatException)
            {
                return false; // 设置项被破坏时拒绝通过，绝不放行
            }
            int iterations = _settings.GetInt("PasswordIterations", DefaultIterations);
            if (iterations <= 0) iterations = DefaultIterations;
            byte[] actual;
            try
            {
                actual = ComputeHash(inputPassword ?? "", salt, iterations);
            }
            catch (ArgumentException)
            {
                return false;
            }
            return FixedTimeEquals(expected, actual);
        }

        /// <summary>启用启动密码或修改密码。已启用时 currentPassword 必须正确；新密码长度 4～32。</summary>
        public void EnableOrChangePassword(string currentPassword, string newPassword)
        {
            if (IsEnabled && !Verify(currentPassword))
                throw new BusinessException("原密码不正确，无法修改或关闭密码。");
            if (string.IsNullOrEmpty(newPassword) || newPassword.Length < 4 || newPassword.Length > 32)
                throw new BusinessException("密码长度须为 4～32 个字符。");

            int iterations = DefaultIterations;
            byte[] salt = new byte[SaltBytes];
            using (var rng = new RNGCryptoServiceProvider()) rng.GetBytes(salt);
            byte[] hash = ComputeHash(newPassword, salt, iterations);

            _settings.SetMany(new[]
            {
                new KeyValuePair<string, string>("PasswordIterations", iterations.ToString(CultureInfo.InvariantCulture)),
                new KeyValuePair<string, string>("PasswordSalt", Convert.ToBase64String(salt)),
                new KeyValuePair<string, string>("PasswordHash", Convert.ToBase64String(hash)),
                new KeyValuePair<string, string>("PasswordEnabled", "1")
            });
            Logger.Info("启动密码已启用或修改（PBKDF2 哈希已保存）。");
        }

        /// <summary>关闭启动密码。已启用时 currentPassword 必须正确；清空盐与哈希。</summary>
        public void DisablePassword(string currentPassword)
        {
            if (IsEnabled && !Verify(currentPassword))
                throw new BusinessException("原密码不正确，无法关闭启动密码。");
            _settings.SetMany(new[]
            {
                new KeyValuePair<string, string>("PasswordEnabled", "0"),
                new KeyValuePair<string, string>("PasswordSalt", ""),
                new KeyValuePair<string, string>("PasswordHash", "")
            });
            Logger.Info("启动密码已关闭。");
        }

        /// <summary>别名：设置/修改启动密码。</summary>
        public void ChangePassword(string currentPassword, string newPassword)
        {
            EnableOrChangePassword(currentPassword, newPassword);
        }

        /// <summary>别名：启用启动密码（当前未启用时无需原密码）。</summary>
        public void Enable(string newPassword)
        {
            EnableOrChangePassword(null, newPassword);
        }

        /// <summary>别名：关闭启动密码。</summary>
        public void Disable(string currentPassword)
        {
            DisablePassword(currentPassword);
        }

        /// <summary>PBKDF2-HMAC-SHA1（Rfc2898DeriveBytes 默认）派生 32 字节哈希。</summary>
        public static byte[] ComputeHash(string password, byte[] salt, int iterations)
        {
            using (var pbkdf2 = new Rfc2898DeriveBytes(password ?? "", salt, iterations))
                return pbkdf2.GetBytes(HashBytes);
        }

        /// <summary>常量时间比较：长度不同也遍历到较短长度并累积差异位，不提前返回。</summary>
        public static bool FixedTimeEquals(byte[] a, byte[] b)
        {
            if (a == null || b == null) return false;
            int diff = a.Length ^ b.Length;
            int len = Math.Min(a.Length, b.Length);
            for (int i = 0; i < len; i++) diff |= a[i] ^ b[i];
            return diff == 0;
        }
    }
}
