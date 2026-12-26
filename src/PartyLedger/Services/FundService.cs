using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// 支部经费服务：两类账（党建经费 / 党费）的分类字典维护、收支流水校验与保存、
    /// 余额（期初 + 累计收入 - 累计支出，全部 C# decimal 循环累算）、超结余警告、历年/当年结余。
    /// </summary>
    public class FundService
    {
        private readonly DbContext _db;
        private readonly FundCategoryRepo _categoryRepo;
        private readonly FundTransactionRepo _txRepo;
        private readonly ActivityRepo _activityRepo;
        private readonly SettingsService _settings;

        public FundService(DbContext db = null)
        {
            _db = db ?? new DbContext();
            _categoryRepo = new FundCategoryRepo(_db);
            _txRepo = new FundTransactionRepo(_db);
            _activityRepo = new ActivityRepo(_db);
            _settings = new SettingsService(_db);
        }

        // ------------------------------------------------------------------ 小工具

        private static string Clean(string s) { return (s ?? "").Trim(); }

        private static bool IsAllFundType(string fundType)
        {
            string ft = Clean(fundType);
            return ft.Length == 0 || ft == "全部" || ft == "全部账别" || string.Equals(ft, "ALL", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsAllDirection(string direction)
        {
            string d = Clean(direction);
            return d.Length == 0 || d == "全部" || string.Equals(d, "ALL", StringComparison.OrdinalIgnoreCase);
        }

        private static void NormalizeTransaction(FundTransaction tx)
        {
            tx.FundType = Clean(tx.FundType);
            tx.Direction = Clean(tx.Direction);
            tx.Summary = Clean(tx.Summary);
            tx.VoucherNo = Clean(tx.VoucherNo);
            tx.HandlerName = Clean(tx.HandlerName);
            tx.ApproverName = Clean(tx.ApproverName);
            tx.Remark = Clean(tx.Remark);
            tx.PayMethod = Clean(tx.PayMethod);
            if (tx.PayMethod.Length == 0) tx.PayMethod = "银行转账";
        }

        // ------------------------------------------------------------------ 收支分类字典

        /// <summary>分类列表。fundType / direction 为 null、""、"全部" 表示不限；onlyActive=true 只返回启用中的分类。</summary>
        public List<FundCategory> GetCategories(string fundType = null, string direction = null, bool onlyActive = false)
        {
            return _categoryRepo.GetAll(IsAllFundType(fundType) ? null : Clean(fundType),
                                        IsAllDirection(direction) ? null : Clean(direction), onlyActive)
                   ?? new List<FundCategory>();
        }

        public FundCategory GetCategory(long id)
        {
            if (id <= 0) return null;
            return _categoryRepo.GetById(id);
        }

        /// <summary>录入收支时可选分类（仅启用中的分类）。</summary>
        public List<FundCategory> GetDefaultCategories(string fundType = null, string direction = null)
        {
            return GetCategories(fundType, direction, true);
        }

        /// <summary>
        /// 新增或编辑收支分类。Id 为空/不存在 → 新增（自动生成 Id、IsBuiltin=false、IsActive=true、SortOrder 自动）；
        /// 已存在 → 仅改名 / 备注 / 默认排序，保留原 FundType / Direction / IsBuiltin / IsActive。
        /// </summary>
        public long SaveCategory(FundCategory c)
        {
            if (c == null) throw new BusinessException("经费分类数据不能为空。");
            string name = Clean(c.Name);
            if (name.Length == 0) throw new BusinessException("分类名称不能为空。");
            if (name.Length > 50) throw new BusinessException("分类名称不能超过 50 个字。");

            FundCategory existing = c.Id > 0 ? _categoryRepo.GetById(c.Id) : null;
            if (existing == null)
            {
                if (c.Id > 0) throw new BusinessException("要编辑的经费分类不存在或已被删除，请刷新后重试。");
                string ft = Clean(c.FundType);
                string dir = Clean(c.Direction);
                if (ft != FundTypes.JG && ft != FundTypes.DF) throw new BusinessException("请选择账别（党建经费或党费）。");
                if (dir != FundDirections.In && dir != FundDirections.Out) throw new BusinessException("请选择收支方向（收入或支出）。");
                if (_categoryRepo.NameExists(ft, dir, name, (long?)null))
                    throw new BusinessException("「" + ft + "」账的" + EnumText.DirectionText(dir) + "分类中已存在名称「" + name + "」，请换一个名称。");

                c.FundType = ft;
                c.Direction = dir;
                c.Name = name;
                c.Remark = Clean(c.Remark);
                c.IsBuiltin = false;
                c.IsActive = true;
                if (c.SortOrder <= 0)
                {
                    var peers = _categoryRepo.GetAll(ft, dir, false) ?? new List<FundCategory>();
                    c.SortOrder = peers.Count == 0 ? 10 : peers.Max(x => x.SortOrder) + 10;
                }
                int newId = _categoryRepo.Insert(c);
                c.Id = newId;
                Logger.Info("新增经费分类 Id=" + newId + "，账别=" + ft + "，方向=" + dir + "，名称=" + name);
                return newId;
            }

            if (_categoryRepo.NameExists(existing.FundType, existing.Direction, name, existing.Id))
                throw new BusinessException("「" + existing.FundType + "」账的" + EnumText.DirectionText(existing.Direction) + "分类中已存在名称「" + name + "」，请换一个名称。");

            c.Id = existing.Id;
            c.Name = name;
            c.FundType = existing.FundType;
            c.Direction = existing.Direction;
            c.IsBuiltin = existing.IsBuiltin;
            c.IsActive = existing.IsActive;
            c.Remark = c.Remark == null ? (existing.Remark ?? "") : Clean(c.Remark);
            if (c.SortOrder <= 0) c.SortOrder = existing.SortOrder;
            _categoryRepo.Update(c);
            Logger.Info("修改经费分类 Id=" + c.Id + "，账别=" + existing.FundType + "，方向=" + existing.Direction + "，名称=" + name);
            return c.Id;
        }

        public void SetCategoryActive(long id, bool active)
        {
            FundCategory existing = id > 0 ? _categoryRepo.GetById(id) : null;
            if (existing == null) throw new BusinessException("经费分类不存在或已被删除，请刷新后重试。");
            _categoryRepo.SetActive(id, active);
            Logger.Info((active ? "启用" : "停用") + "经费分类 Id=" + id + "，名称=" + existing.Name);
        }

        /// <summary>删除自定义分类：内置分类或已被流水引用的分类会抛 BusinessException（引导改为停用）。</summary>
        public void DeleteCategory(long id)
        {
            FundCategory existing = id > 0 ? _categoryRepo.GetById(id) : null;
            if (existing == null) throw new BusinessException("经费分类不存在或已被删除，请刷新后重试。");
            _categoryRepo.DeleteIfUnused(id);
            Logger.Info("删除经费分类 Id=" + id + "，名称=" + existing.Name);
        }

        // ------------------------------------------------------------------ 收支校验

        /// <summary>收支流水硬校验（errors 为空即通过）。软性的超结余警告见 CheckOverdraft，不在此处阻断。</summary>
        public bool Validate(FundTransaction tx, out List<string> errors)
        {
            errors = new List<string>();
            if (tx == null) { errors.Add("收支数据不能为空。"); return false; }

            string fundType = Clean(tx.FundType);
            if (fundType != FundTypes.JG && fundType != FundTypes.DF) errors.Add("请选择账别（党建经费或党费）。");
            if (tx.BizDate == default(DateTime)) errors.Add("业务日期无效，请重新选择。");

            string direction = Clean(tx.Direction);
            bool directionValid = direction == FundDirections.In || direction == FundDirections.Out;
            if (!directionValid) errors.Add("请选择收支方向（收入或支出）。");

            FundCategory category = tx.CategoryId > 0 ? _categoryRepo.GetById(tx.CategoryId) : null;
            if (category == null)
            {
                errors.Add("请选择收支分类。");
            }
            else
            {
                if (category.FundType != fundType)
                    errors.Add("所选分类「" + category.Name + "」不属于当前账别，请重新选择收支分类。");
                else if (category.Direction != direction)
                    errors.Add("所选分类「" + category.Name + "」的收支方向与当前方向不一致，请重新选择收支分类。");
                if (!category.IsActive)
                {
                    bool keepOriginal = false;
                    if (tx.Id > 0)
                    {
                        FundTransaction old = _txRepo.GetById(tx.Id);
                        keepOriginal = old != null && old.CategoryId == tx.CategoryId;
                    }
                    if (!keepOriginal) errors.Add("该分类已停用，请选启用分类。");
                }
            }

            string summary = Clean(tx.Summary);
            if (summary.Length == 0) errors.Add("摘要不能为空。");
            else if (summary.Length > 200) errors.Add("摘要不能超过 200 个字。");

            if (tx.Amount <= 0m) errors.Add("收支金额必须是大于 0 的数字。");
            else if (decimal.Round(tx.Amount, 2, MidpointRounding.AwayFromZero) != tx.Amount) errors.Add("收支金额最多支持两位小数（角、分）。");

            if (tx.VoucherCount < 0) errors.Add("凭证/票据张数不能为负数。");

            if (tx.ActivityId.HasValue)
            {
                if (tx.ActivityId.Value <= 0 || _activityRepo.GetById(tx.ActivityId.Value) == null)
                    errors.Add("关联的活动不存在或已被删除，请重新选择关联活动（或清空关联）。");
            }

            if (tx.Id > 0 && _txRepo.GetById(tx.Id) == null)
                errors.Add("要编辑的收支记录不存在或已被删除，请刷新后重试。");

            return errors.Count == 0;
        }

        /// <summary>
        /// 超结余警告（不阻断）：模拟保存后的本账别账面余额；编辑时先排除本条原金额再代入新金额。
        /// 仅当方向为支出且保存后该账别余额 &lt; 0 时 NeedsWarning=true，Message 为完整的确认文案。
        /// </summary>
        public OverdraftCheck CheckOverdraft(FundTransaction tx)
        {
            OverdraftCheck result = new OverdraftCheck();
            if (tx == null) return result;
            string fundType = Clean(tx.FundType);
            if (fundType != FundTypes.JG && fundType != FundTypes.DF)
            {
                result.ProjectedBalance = result.CurrentBalance;
                return result;
            }

            FundTransaction existing = tx.Id > 0 ? _txRepo.GetById(tx.Id) : null;
            List<FundTransaction> records = _txRepo.GetAllForBalance(fundType) ?? new List<FundTransaction>();
            decimal opening = GetOpening(fundType);
            decimal current = opening;
            for (int i = 0; i < records.Count; i++)
            {
                FundTransaction r = records[i];
                if (r == null) continue;
                if (existing != null && r.Id == existing.Id) continue; // 编辑：先排除本条原金额
                current += r.SignedAmount;
            }
            result.CurrentBalance = current;

            if (Clean(tx.Direction) != FundDirections.Out)
            {
                result.ProjectedBalance = current;
                result.NeedsWarning = false;
                return result;
            }

            decimal projected = current - tx.Amount;
            result.ProjectedBalance = projected;
            if (projected < 0m)
            {
                result.NeedsWarning = true;
                result.Message = "保存后「" + fundType + "」账的账面结余将为 " + MoneyHelper.FormatMoney2(projected) +
                                 " 元（出现负数/结余不足）。是否仍要保存？";
            }
            return result;
        }

        /// <summary>
        /// 保存收支流水（新增 Id&lt;=0 / 编辑 Id&gt;0）。硬校验失败抛 BusinessException；
        /// 超结余只警告不阻断（UI 应先调 CheckOverdraft 并在 NeedsWarning 时让用户确认后再调用本方法）。
        /// </summary>
        public long Save(FundTransaction tx)
        {
            return Save(tx, true);
        }

        /// <summary>
        /// 保存收支流水。confirmedOverdraft=false 时若保存后本账别账面结余为负，抛 BusinessException（Message 为警告文案），
        /// 由调用方确认后以 confirmedOverdraft=true 重试。
        /// </summary>
        public long Save(FundTransaction tx, bool confirmedOverdraft)
        {
            if (tx == null) throw new BusinessException("收支数据不能为空。");
            NormalizeTransaction(tx);

            List<string> errors;
            if (!Validate(tx, out errors))
                throw new BusinessException("收支信息未通过校验，未保存：\r\n" + string.Join("\r\n", errors.ToArray()));

            if (!confirmedOverdraft)
            {
                OverdraftCheck chk = CheckOverdraft(tx);
                if (chk.NeedsWarning) throw new BusinessException(chk.Message);
            }

            FundCategory category = _categoryRepo.GetById(tx.CategoryId);
            tx.CategoryNameSnapshot = category != null ? (category.Name ?? "") : "";

            string now = DateHelper.NowStamp();
            tx.UpdatedAt = now;
            if (tx.Id <= 0)
            {
                tx.Id = 0;
                tx.CreatedAt = string.IsNullOrEmpty(tx.CreatedAt) ? now : tx.CreatedAt;
                int newId = _txRepo.Insert(tx);
                tx.Id = newId;
                Logger.Info("新增经费流水 Id=" + newId + "，账别=" + tx.FundType + "，方向=" + tx.Direction +
                            "，分类=" + tx.CategoryNameSnapshot + "，金额=" + MoneyHelper.FormatMoney2(tx.Amount));
                return newId;
            }

            _txRepo.Update(tx);
            Logger.Info("修改经费流水 Id=" + tx.Id + "，账别=" + tx.FundType + "，方向=" + tx.Direction +
                        "，分类=" + tx.CategoryNameSnapshot + "，金额=" + MoneyHelper.FormatMoney2(tx.Amount));
            return tx.Id;
        }

        /// <summary>校验文本金额（供 UI 输入框使用）：大于 0、最多两位小数。</summary>
        public bool ValidateAmountText(string input, out decimal amount, out string error)
        {
            return MoneyHelper.TryParseFundAmount(input, out amount, out error);
        }

        public void DeleteTransaction(long id)
        {
            FundTransaction existing = id > 0 ? _txRepo.GetById(id) : null;
            if (existing == null) throw new BusinessException("要删除的收支记录不存在或已被删除，请刷新后重试。");
            _txRepo.Delete(id);
            Logger.Info("删除经费流水 Id=" + id + "，账别=" + existing.FundType + "，方向=" + existing.Direction +
                        "，金额=" + MoneyHelper.FormatMoney2(existing.Amount));
        }

        /// <summary>读取单条收支流水（含当前分类名与活动标题）；不存在返回 null。</summary>
        public FundTransaction GetTransaction(long id)
        {
            if (id <= 0) return null;
            return _txRepo.GetById(id);
        }

        /// <summary>某活动关联的全部收支（BizDate ASC, Id ASC）。</summary>
        public List<FundTransaction> GetTransactionsForActivity(long activityId)
        {
            if (activityId <= 0) return new List<FundTransaction>();
            return _txRepo.GetByActivity(activityId) ?? new List<FundTransaction>();
        }

        /// <summary>收支流水查询。fundTypeOrNull / direction 为 null、""、"全部" 表示不限。</summary>
        public List<FundTransaction> GetTransactions(string fundTypeOrNull = null, DateTime? from = null, DateTime? to = null,
            string direction = null, long? categoryId = null, string keyword = null, bool sortAsc = false)
        {
            return _txRepo.GetAllFiltered(IsAllFundType(fundTypeOrNull) ? null : Clean(fundTypeOrNull),
                                          from, to,
                                          IsAllDirection(direction) ? null : Clean(direction),
                                          categoryId,
                                          string.IsNullOrWhiteSpace(keyword) ? null : keyword.Trim(),
                                          sortAsc)
                   ?? new List<FundTransaction>();
        }

        /// <summary>某活动关联收支的汇总（笔数、收支合计、明细）。</summary>
        public ActivityFundSummary GetActivityFundSummary(long activityId)
        {
            List<FundTransaction> list = GetTransactionsForActivity(activityId);
            ActivityFundSummary s = new ActivityFundSummary();
            s.ActivityId = activityId;
            s.Transactions = list;
            s.Count = list.Count;
            for (int i = 0; i < list.Count; i++)
            {
                FundTransaction t = list[i];
                if (t == null) continue;
                if (t.Direction == FundDirections.In)
                {
                    s.IncomeCount++;
                    s.IncomeTotal += t.Amount;
                }
                else if (t.Direction == FundDirections.Out)
                {
                    s.ExpenseCount++;
                    s.ExpenseTotal += t.Amount;
                }
            }
            return s;
        }

        // ------------------------------------------------------------------ 期初 / 余额

        /// <summary>期初结转：JG→OpeningBalance_JG，DF→OpeningBalance_DF；null/""/"全部"/"ALL"→两账期初之和。</summary>
        public decimal GetOpening(string fundTypeOrNull)
        {
            if (IsAllFundType(fundTypeOrNull))
            {
                return _settings.GetDecimal(AppSettingKeys.OpeningBalanceJG, 0m) +
                       _settings.GetDecimal(AppSettingKeys.OpeningBalanceDF, 0m);
            }
            string ft = Clean(fundTypeOrNull);
            if (ft == FundTypes.JG) return _settings.GetDecimal(AppSettingKeys.OpeningBalanceJG, 0m);
            if (ft == FundTypes.DF) return _settings.GetDecimal(AppSettingKeys.OpeningBalanceDF, 0m);
            return 0m;
        }

        /// <summary>当前账面余额 = 期初 + Σ收入 - Σ支出（C# decimal 逐笔累加）；不传或传"全部"为两账合计。</summary>
        public decimal GetCurrentBalance(string fundTypeOrNull = null)
        {
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : Clean(fundTypeOrNull);
            List<FundTransaction> records = _txRepo.GetAllForBalance(ft) ?? new List<FundTransaction>();
            return ComputeBalance(records, GetOpening(ft));
        }

        /// <summary>单账别（或合并）汇总：期初结转、累计收入、累计支出、当前账面结余、笔数。</summary>
        public FundAccountSummary GetAccountSummary(string fundTypeOrNull = null)
        {
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : Clean(fundTypeOrNull);
            List<FundTransaction> records = _txRepo.GetAllForBalance(ft) ?? new List<FundTransaction>();
            FundAccountSummary s = new FundAccountSummary();
            s.FundType = all ? "全部" : (ft ?? "");
            s.Opening = GetOpening(all ? null : ft);
            decimal income = 0m, expense = 0m;
            for (int i = 0; i < records.Count; i++)
            {
                FundTransaction t = records[i];
                if (t == null) continue;
                if (t.Direction == FundDirections.In) income += t.Amount;
                else if (t.Direction == FundDirections.Out) expense += t.Amount;
            }
            s.TotalIncome = income;
            s.TotalExpense = expense;
            s.Count = records.Count;
            s.Balance = s.Opening + income - expense;
            return s;
        }

        /// <summary>纯函数：余额 = 期初 + Σ SignedAmount（收入为正、支出为负），全部 decimal 累加。</summary>
        public static decimal ComputeBalance(IEnumerable<FundTransaction> records, decimal opening)
        {
            decimal balance = opening;
            if (records != null)
            {
                foreach (FundTransaction t in records)
                {
                    if (t == null) continue;
                    balance += t.SignedAmount;
                }
            }
            return balance;
        }

        // ------------------------------------------------------------------ 当年指标 / 历年结余

        /// <summary>
        /// 当年结余指标（§6.7 精确公式）：
        /// CarryIn = opening + Σ(ToDb(BizDate) &lt; "yyyy-01-01" 的 SignedAmount)；
        /// YearIncome / YearExpense = 日期在 ["yyyy-01-01", "yyyy-12-31"] 内的收入 / 支出（else 视为支出）；
        /// YearNet = YearIncome - YearExpense；YearEndTotal = CarryIn + YearNet。
        /// fundTypeOrNull 为 null/""/"全部"/"ALL" 时合并两账：流水取全部账别、opening 取两账期初之和。
        /// </summary>
        public FundBalanceIndicators BuildBalanceIndicators(string fundTypeOrNull, int year)
        {
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : Clean(fundTypeOrNull);
            List<FundTransaction> records = _txRepo.GetAllForBalance(ft) ?? new List<FundTransaction>();
            return BuildBalanceIndicators(records, GetOpening(all ? null : ft), year);
        }

        public static FundBalanceIndicators BuildBalanceIndicators(IEnumerable<FundTransaction> records, decimal opening, int year)
        {
            FundBalanceIndicators ind = new FundBalanceIndicators();
            ind.CarryIn = opening;
            string yStart = year.ToString("D4", CultureInfo.InvariantCulture) + "-01-01";
            string yEnd = year.ToString("D4", CultureInfo.InvariantCulture) + "-12-31";
            decimal yearIn = 0m, yearOut = 0m;
            if (records != null)
            {
                foreach (FundTransaction t in records)
                {
                    if (t == null) continue;
                    string d = DateHelper.ToDb(t.BizDate);
                    int cStart = string.CompareOrdinal(d, yStart);
                    if (cStart < 0)
                    {
                        ind.CarryIn += t.SignedAmount;
                    }
                    else if (string.CompareOrdinal(d, yEnd) <= 0)
                    {
                        if (t.Direction == FundDirections.In) yearIn += t.Amount;
                        else yearOut += t.Amount;
                    }
                }
            }
            ind.YearIncome = yearIn;
            ind.YearExpense = yearOut;
            ind.YearNet = yearIn - yearOut;
            ind.YearEndTotal = ind.CarryIn + (yearIn - yearOut);

            // 自洽校验：opening + Σ(ToDb(BizDate) <= "yyyy-12-31" 的 SignedAmount) 应与 YearEndTotal 一致。
            decimal directEnd = opening;
            if (records != null)
            {
                foreach (FundTransaction t in records)
                {
                    if (t == null) continue;
                    string d = DateHelper.ToDb(t.BizDate);
                    if (string.CompareOrdinal(d, yEnd) <= 0) directEnd += t.SignedAmount;
                }
            }
            if (directEnd != ind.YearEndTotal)
            {
                Logger.Error(null, "经费年度结余自洽校验不一致：year=" + year + "，opening=" + opening.ToString(CultureInfo.InvariantCulture) +
                                   "，YearEndTotal=" + ind.YearEndTotal.ToString(CultureInfo.InvariantCulture) +
                                   "，directEnd=" + directEnd.ToString(CultureInfo.InvariantCulture));
            }
            return ind;
        }

        /// <summary>
        /// 历年结余行：年份集合 = 所有（或指定账别）流水 BizDate.Year ∪ {今年}，升序；
        /// 每行用当年结余指标公式；上一年 YearEndTotal 恒等于下一年 CarryIn。
        /// </summary>
        public List<YearlyBalanceRow> BuildYearlyRows(string fundTypeOrNull = null)
        {
            bool all = IsAllFundType(fundTypeOrNull);
            string ft = all ? null : Clean(fundTypeOrNull);
            List<FundTransaction> records = _txRepo.GetAllForBalance(ft) ?? new List<FundTransaction>();
            return BuildYearlyRows(records, GetOpening(all ? null : ft));
        }

        public static List<YearlyBalanceRow> BuildYearlyRows(IEnumerable<FundTransaction> records, decimal opening, int? currentYear = null)
        {
            List<FundTransaction> list = new List<FundTransaction>();
            if (records != null) foreach (FundTransaction t in records) if (t != null) list.Add(t);

            SortedSet<int> years = new SortedSet<int>();
            for (int i = 0; i < list.Count; i++) years.Add(list[i].BizDate.Year);
            years.Add(currentYear ?? DateTime.Today.Year);

            List<YearlyBalanceRow> rows = new List<YearlyBalanceRow>();
            foreach (int y in years)
            {
                FundBalanceIndicators ind = BuildBalanceIndicators(list, opening, y);
                YearlyBalanceRow row = new YearlyBalanceRow();
                row.Year = y;
                row.CarryIn = ind.CarryIn;
                row.YearIncome = ind.YearIncome;
                row.YearExpense = ind.YearExpense;
                row.YearNet = ind.YearNet;
                row.YearEndTotal = ind.YearEndTotal;
                rows.Add(row);
            }
            return rows;
        }
    }
}
