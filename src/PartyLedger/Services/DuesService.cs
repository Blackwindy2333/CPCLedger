using System;
using System.Collections.Generic;
using System.Data.SQLite;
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
    /// 党费服务：按月整表保存（单事务、全部校验通过才落库、完全空白行规则）、
    /// 单人年度 / 单月 / 支部年度三类汇总纯函数、连续未缴分级（“/”跳过不打断）、
    /// 党费年度已缴参考合计。不写 FundTransaction。
    /// </summary>
    public class DuesService
    {
        private readonly DbContext _db;
        private readonly MemberRepo _members;
        private readonly DuesRecordRepo _records;
        private readonly SettingsService _settings;

        public DuesService(DbContext db)
            : this(db ?? new DbContext(), null, null, null)
        {
        }

        public DuesService(DbContext db, MemberRepo members, DuesRecordRepo records, SettingsService settings)
        {
            _db = db ?? new DbContext();
            _members = members ?? new MemberRepo(_db);
            _records = records ?? new DuesRecordRepo(_db);
            _settings = settings ?? new SettingsService(_db);
        }

        // ==================================================================
        // 取数与范围
        // ==================================================================

        /// <summary>统计/登记范围：未勾「包含已转出」→ 仅 LeaveBranchDate 为空的在册党员；勾上 → 全部党员。按姓名排序（Ordinal，稳定确定）。</summary>
        public List<Member> ResolveScopeMembers(bool includeTransferred)
        {
            List<Member> list = _members.GetAll("", includeTransferred ? "All" : "OnRoster");
            return SortMembers(list);
        }

        public List<DuesRecord> GetMonthRecords(string ym)
        {
            List<DuesRecord> list = _records.GetByMonth(ym);
            return list ?? new List<DuesRecord>();
        }

        public List<DuesRecord> GetYearRecords(int year)
        {
            List<DuesRecord> list = _records.GetByYear(year);
            return list ?? new List<DuesRecord>();
        }

        public List<DuesRecord> GetMemberRecords(long memberId)
        {
            List<DuesRecord> list = _records.GetByMember(memberId);
            return list ?? new List<DuesRecord>();
        }

        public DuesRecord GetOne(long memberId, string ym)
        {
            return _records.GetOne(memberId, ym);
        }

        /// <summary>
        /// 「按月登记」Tab 加载模型：scopeMembers 严格按勾选口径；本月已有记录但不在范围内的党员追加到表尾（ExtraMembers）。
        /// </summary>
        public DuesMonthEditModel LoadMonthForEdit(string ym, bool includeTransferred)
        {
            if (!DateHelper.IsValidMonth(ym)) throw new BusinessException("年月格式无效（应为 yyyy-MM）。");
            List<Member> scope = ResolveScopeMembers(includeTransferred);
            List<DuesRecord> monthRecords = GetMonthRecords(ym);
            var byMember = new Dictionary<long, DuesRecord>();
            foreach (DuesRecord r in monthRecords) { if (r != null) byMember[r.MemberId] = r; }

            var model = new DuesMonthEditModel { YearMonth = ym, ScopeMembers = scope, RecordsByMember = byMember };
            var seen = new HashSet<long>();
            foreach (Member m in scope)
            {
                if (m == null) continue;
                seen.Add(m.Id);
                DuesRecord r;
                byMember.TryGetValue(m.Id, out r);
                model.Rows.Add(BuildEditRow(m, r));
            }

            // 本月已有记录但不在 scopeMembers 中的党员（例如刚转出但有记录）→ 追加显示，保证已有数据能看能改
            var extras = new List<Member>();
            if (byMember.Count > 0)
            {
                var all = _members.GetAll("", "All") ?? new List<Member>();
                var byId = new Dictionary<long, Member>();
                foreach (Member m in all) { if (m != null) byId[m.Id] = m; }
                foreach (Member m in all)
                {
                    if (m == null || seen.Contains(m.Id)) continue;
                    if (!byMember.ContainsKey(m.Id)) continue;
                    extras.Add(m);
                    seen.Add(m.Id);
                }
                extras = SortMembers(extras);
                foreach (Member m in extras)
                {
                    model.ExtraMembers.Add(m);
                    model.Rows.Add(BuildEditRow(m, byMember[m.Id]));
                }
            }
            return model;
        }

        private static DuesEditRow BuildEditRow(Member m, DuesRecord r)
        {
            var row = new DuesEditRow { MemberId = m.Id, MemberName = m.Name ?? "" };
            if (r != null)
            {
                if (r.IsSlash) { row.AmountText = "/"; row.IsPaid = false; }
                else { row.AmountText = MoneyHelper.FormatDuesNullable(r.Amount); row.IsPaid = r.IsPaid; }
            }
            return row;
        }

        // ==================================================================
        // 按月整表保存
        // ==================================================================

        public bool SaveMonthBatch(string ym, List<DuesEditRow> editRows, out string message)
        {
            List<string> errors;
            return SaveMonthBatch(ym, editRows, out message, out errors);
        }

        /// <summary>
        /// 整表保存：先校验 ym 与全部行（金额解析），任何一行出错则数据库零改动并返回 false；
        /// 全部通过后在单事务内逐行 Upsert。完全空白行（未标 /、未勾已缴、金额空）：库中原本无记录 → 跳过不插；已有记录 → UPDATE 为空白。
        /// </summary>
        public bool SaveMonthBatch(string ym, List<DuesEditRow> editRows, out string message, out List<string> errors)
        {
            errors = new List<string>();
            message = "";
            if (!DateHelper.IsValidMonth(ym))
            {
                message = "年月格式无效（应为 yyyy-MM），本月数据未保存。";
                errors.Add("年月格式无效（应为 yyyy-MM）");
                return false;
            }
            if (editRows == null || editRows.Count == 0)
            {
                message = "没有可保存的党费登记行，本月数据未保存。";
                errors.Add("没有可保存的党费登记行");
                return false;
            }

            // 第一步：内存解析全部行，不落库
            var parsed = new List<DuesRecord>();
            var seen = new HashSet<long>();
            for (int i = 0; i < editRows.Count; i++)
            {
                DuesEditRow row = editRows[i];
                string displayName = row == null ? ("第 " + (i + 1).ToString(CultureInfo.InvariantCulture) + " 行")
                                                 : ((row.MemberName ?? "").Trim());
                if (row == null)
                {
                    errors.Add(displayName + "：登记行为空。");
                    continue;
                }
                if (row.MemberId <= 0)
                {
                    errors.Add(displayName + "：缺少党员编号，无法保存该行。");
                    continue;
                }
                if (!seen.Add(row.MemberId))
                {
                    errors.Add(displayName + "：同一党员在本月登记名单中出现多次，请检查后重试。");
                    continue;
                }
                bool isSlash;
                decimal? amount;
                string error;
                if (!MoneyHelper.TryParseDuesAmountInput(row.AmountText, out isSlash, out amount, out error))
                {
                    errors.Add(displayName + "：" + error);
                    continue;
                }
                var r = new DuesRecord
                {
                    MemberId = row.MemberId,
                    YearMonth = ym,
                    Amount = isSlash ? (decimal?)null : amount,
                    IsPaid = isSlash ? false : row.IsPaid,
                    IsSlash = isSlash
                };
                parsed.Add(r);
            }

            if (errors.Count > 0)
            {
                var sb = new StringBuilder();
                sb.Append("本月数据未保存，请修改以下 ").Append(errors.Count.ToString(CultureInfo.InvariantCulture)).Append(" 处问题后重新保存：\r\n");
                foreach (string e in errors) sb.Append("· ").Append(e).Append("\r\n");
                message = sb.ToString().TrimEnd('\r', '\n');
                return false;
            }

            // 第二步：单事务批量保存
            var existing = new HashSet<long>();
            foreach (DuesRecord r in GetMonthRecords(ym)) { if (r != null) existing.Add(r.MemberId); }
            string now = DateHelper.NowStamp();
            int written = 0;
            int slashCount = 0;
            int unfilledPaid = 0;
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                foreach (DuesRecord r in parsed)
                {
                    bool blank = !r.IsSlash && !r.IsPaid && !r.Amount.HasValue;
                    if (blank && !existing.Contains(r.MemberId))
                    {
                        // 完全空白行且库中原本没有记录 → 跳过不插入，保持「未录入」干净
                        continue;
                    }
                    r.CreatedAt = now;
                    r.UpdatedAt = now;
                    _records.Upsert(conn, tx, r);
                    written++;
                    if (r.IsSlash) slashCount++;
                    if (!r.IsSlash && r.IsPaid && !r.Amount.HasValue) unfilledPaid++;
                }
            });

            DateTime mk = DateHelper.MonthStart(ym);
            var msg = new StringBuilder();
            msg.Append(mk.Year.ToString(CultureInfo.InvariantCulture)).Append("年")
               .Append(mk.Month.ToString(CultureInfo.InvariantCulture)).Append("月党费登记已保存。");
            if (unfilledPaid > 0)
            {
                msg.Append("其中 ").Append(unfilledPaid.ToString(CultureInfo.InvariantCulture))
                   .Append(" 人标记已缴纳但未填金额，请确认是否补充金额。");
            }
            message = msg.ToString();
            Logger.Info("党费按月登记保存：" + ym + "，写入 " + written.ToString(CultureInfo.InvariantCulture) +
                        " 条（标“/” " + slashCount.ToString(CultureInfo.InvariantCulture) + " 条）");
            return true;
        }

        // ==================================================================
        // 三类汇总纯函数
        // ==================================================================

        /// <summary>单人年度汇总（12 行）。memberRecordsAllYears 可传全党员记录，内部按 MemberId 与年份过滤。</summary>
        public MemberDuesYearSummary BuildMemberSummary(Member member, int year, List<DuesRecord> memberRecordsAllYears)
        {
            if (member == null) throw new ArgumentNullException("member");
            var result = new MemberDuesYearSummary
            {
                MemberId = member.Id,
                MemberName = member.Name ?? ""
            };
            var byMonth = new Dictionary<string, DuesRecord>(StringComparer.Ordinal);
            if (memberRecordsAllYears != null)
            {
                foreach (DuesRecord r in memberRecordsAllYears)
                {
                    if (r == null) continue;
                    if (r.MemberId != member.Id) continue;
                    if (!IsYearMonthOf(r.YearMonth, year)) continue;
                    byMonth[r.YearMonth] = r; // 同一月多条时后一条为准
                }
            }

            for (int m = 1; m <= 12; m++)
            {
                string ym = FormatYearMonth(year, m);
                DuesRecord r;
                bool has = byMonth.TryGetValue(ym, out r) && r != null;
                var cell = new DuesMonthCellView { YearMonth = ym, HasRecord = has };
                if (!has)
                {
                    cell.StatusText = "未录入";
                    cell.AmountDisplay = "";
                    // 年度汇总口径：未标“/”的未录入月同样计入未缴月数（Paid + Unpaid + Slash 恒等于 12）
                    result.UnpaidMonths++;
                }
                else if (r.IsSlash)
                {
                    cell.IsSlash = true;
                    cell.IsPaid = false;
                    cell.StatusText = "/";
                    cell.AmountDisplay = "/";
                    result.SlashMonths++;
                }
                else if (r.IsPaid)
                {
                    cell.IsPaid = true;
                    cell.PaidAmount = r.Amount ?? 0m;
                    cell.StatusText = "已缴";
                    cell.AmountDisplay = MoneyHelper.FormatDuesNullable(r.Amount);
                    result.PaidMonths++;
                    result.PaidAmountSum += cell.PaidAmount;
                    if (string.IsNullOrEmpty(cell.AmountDisplay)) result.UnfilledPaidCount++;
                }
                else
                {
                    cell.StatusText = "未缴";
                    cell.AmountDisplay = MoneyHelper.FormatDuesNullable(r.Amount);
                    result.UnpaidMonths++;
                }
                result.Rows.Add(cell);
            }
            return result;
        }

        /// <summary>
        /// 单月汇总：对 scopeMembers 逐个套用该月记录。未录入 → 未缴；“/” → 不进基数、不进已缴、不进未缴；
        /// 已缴未填金额 → 计入已缴人数，金额按 0 计，UnfilledPaidCount++。范围外党员的记录一律忽略。
        /// </summary>
        public DuesMonthSummary BuildMonthSummary(string ym, List<Member> scopeMembers, List<DuesRecord> monthRecords)
        {
            var result = new DuesMonthSummary { YearMonth = ym ?? "" };
            var byMember = new Dictionary<long, DuesRecord>();
            if (monthRecords != null)
            {
                foreach (DuesRecord r in monthRecords)
                {
                    if (r == null) continue;
                    if (!string.IsNullOrEmpty(r.YearMonth) && !string.Equals(r.YearMonth, ym, StringComparison.Ordinal)) continue;
                    byMember[r.MemberId] = r;
                }
            }

            var unpaidNames = new List<string>();
            int slash = 0;
            int paid = 0;
            if (scopeMembers != null)
            {
                foreach (Member m in scopeMembers)
                {
                    if (m == null) continue;
                    string name = m.Name ?? "";
                    DuesRecord r;
                    bool has = byMember.TryGetValue(m.Id, out r) && r != null;
                    var cell = new DuesMonthCellSummary { MemberId = m.Id, MemberName = name };
                    if (has && r.IsSlash)
                    {
                        slash++;
                        cell.StatusText = "/";
                        cell.AmountDisplay = "/";
                        cell.Paid = false;
                    }
                    else if (has && r.IsPaid)
                    {
                        paid++;
                        if (r.Amount.HasValue) result.PaidAmountSum += r.Amount.Value;
                        else result.UnfilledPaidCount++;
                        cell.StatusText = "已缴";
                        cell.AmountDisplay = MoneyHelper.FormatDuesNullable(r.Amount);
                        cell.Paid = true;
                    }
                    else
                    {
                        unpaidNames.Add(name);
                        cell.StatusText = has ? "未缴" : "未录入";
                        cell.AmountDisplay = has ? MoneyHelper.FormatDuesNullable(r.Amount) : "";
                        cell.Paid = false;
                    }
                    result.Rows.Add(cell);
                }
            }

            result.ScopeCount = result.Rows.Count;
            result.SlashCount = slash;
            result.BaseCount = result.ScopeCount - slash;
            result.PaidCount = paid;
            result.UnpaidCount = unpaidNames.Count;
            result.PayRate = result.BaseCount > 0 ? (decimal)paid / (decimal)result.BaseCount : 0m;
            result.UnpaidNamesText = unpaidNames.Count == 0 ? "无" : string.Join("、", unpaidNames.ToArray());
            return result;
        }

        /// <summary>
        /// 支部年度汇总：12 个月按 BuildMonthSummary 汇总 + 每位 scope 成员的 BuildMemberSummary；
        /// 末尾做对账自检（按人合计必须等于按月合计），不一致记 Error 日志并抛 InvalidOperationException 阻断导出。
        /// </summary>
        public BranchYearDuesSummary BuildBranchYearSummary(int year, List<Member> scopeMembers, List<DuesRecord> yearRecords)
        {
            List<Member> members = scopeMembers == null ? new List<Member>() : scopeMembers.Where(x => x != null).ToList();
            List<DuesRecord> records = yearRecords ?? new List<DuesRecord>();
            var result = new BranchYearDuesSummary { Year = year };

            for (int m = 1; m <= 12; m++)
            {
                string ym = FormatYearMonth(year, m);
                var subset = new List<DuesRecord>();
                foreach (DuesRecord r in records)
                {
                    if (r != null && string.Equals(r.YearMonth, ym, StringComparison.Ordinal)) subset.Add(r);
                }
                DuesMonthSummary ms = BuildMonthSummary(ym, members, subset);
                result.MonthlyRows.Add(ms);
                result.TotalPaidAmount += ms.PaidAmountSum;
                result.TotalPaidPersonTimes += ms.PaidCount;
                result.TotalUnpaidPersonTimes += ms.UnpaidCount;
                result.TotalSlashPersonTimes += ms.SlashCount;
                result.TotalBasePersonTimes += ms.BaseCount;
            }

            foreach (Member mem in members)
            {
                result.MemberSummaries.Add(BuildMemberSummary(mem, year, records));
            }
            result.OverallPayRate = result.TotalBasePersonTimes > 0
                ? (decimal)result.TotalPaidPersonTimes / (decimal)result.TotalBasePersonTimes
                : 0m;

            // 对账自检：按人合计必须等于按月合计
            int sumPaidMonths = 0, sumUnpaidMonths = 0, sumSlashMonths = 0;
            decimal sumPaidAmount = 0m;
            foreach (MemberDuesYearSummary s in result.MemberSummaries)
            {
                sumPaidMonths += s.PaidMonths;
                sumUnpaidMonths += s.UnpaidMonths;
                sumSlashMonths += s.SlashMonths;
                sumPaidAmount += s.PaidAmountSum;
            }
            if (sumPaidMonths != result.TotalPaidPersonTimes ||
                sumUnpaidMonths != result.TotalUnpaidPersonTimes ||
                sumSlashMonths != result.TotalSlashPersonTimes ||
                sumPaidAmount != result.TotalPaidAmount)
            {
                string mismatch = string.Format(CultureInfo.InvariantCulture,
                    "支部年度党费汇总对账自检失败（{0} 年）：按人合计 已缴{1}/未缴{2}/空缺{3}/金额{4}，按月合计 已缴{5}/未缴{6}/空缺{7}/金额{8}，两者不一致，已阻断导出。",
                    year, sumPaidMonths, sumUnpaidMonths, sumSlashMonths, sumPaidAmount,
                    result.TotalPaidPersonTimes, result.TotalUnpaidPersonTimes, result.TotalSlashPersonTimes, result.TotalPaidAmount);
                Logger.Error(null, mismatch);
                throw new InvalidOperationException(mismatch);
            }
            return result;
        }

        // ==================================================================
        // 取数 + 汇总的便捷封装（UI / 导出直接调用）
        // ==================================================================

        public DuesMonthSummary GetMonthSummary(string ym, bool includeTransferred = false)
        {
            List<Member> scope = ResolveScopeMembers(includeTransferred);
            return BuildMonthSummary(ym, scope, GetMonthRecords(ym));
        }

        public MemberDuesYearSummary GetMemberYearSummary(long memberId, int year)
        {
            Member member = _members.GetById(memberId);
            if (member == null) throw new BusinessException("该党员档案不存在或已被删除。");
            return BuildMemberSummary(member, year, GetMemberRecords(memberId));
        }

        public BranchYearDuesSummary GetBranchYearSummary(int year, bool includeTransferred = false)
        {
            List<Member> scope = ResolveScopeMembers(includeTransferred);
            return BuildBranchYearSummary(year, scope, GetYearRecords(year));
        }

        /// <summary>各党员年度汇总列表（按 scope 顺序），供「各党员年度党费汇总表」。</summary>
        public List<MemberDuesYearSummary> GetYearMatrix(int year, bool includeTransferred = false)
        {
            List<Member> scope = ResolveScopeMembers(includeTransferred);
            List<DuesRecord> records = GetYearRecords(year);
            var list = new List<MemberDuesYearSummary>();
            foreach (Member m in scope) list.Add(BuildMemberSummary(m, year, records));
            return list;
        }

        /// <summary>
        /// 本年度所有 DuesRecord 中 IsPaid=1 且 IsSlash=0 的 Amount 原值合计（同一年度记录只计一次），
        /// 供经费「新增收入」弹窗党费参考值：不分是否转出、不自动写入 FundTransaction。
        /// </summary>
        public decimal GetYearPaidAmountSum(int year)
        {
            decimal sum = 0m;
            foreach (DuesRecord r in GetYearRecords(year))
            {
                if (r == null || r.IsSlash || !r.IsPaid || !r.Amount.HasValue) continue;
                sum += r.Amount.Value;
            }
            return sum;
        }

        // ==================================================================
        // 连续未缴分级提醒
        // ==================================================================

        /// <summary>便捷版：阈值从设置读取 DuesOverdueWarn1(3) / DuesOverdueWarn2(5) / DuesOverdueSerious(6)。</summary>
        public DuesArrearsInfo EvaluateArrears(Member member, DateTime today)
        {
            List<DuesRecord> records = (member == null || member.Id <= 0) ? new List<DuesRecord>() : GetMemberRecords(member.Id);
            return EvaluateArrears(member, records, today);
        }

        public DuesArrearsInfo EvaluateArrears(Member member, List<DuesRecord> memberAllRecords, DateTime today)
        {
            int warn1 = _settings.GetInt("DuesOverdueWarn1", 3);
            int warn2 = _settings.GetInt("DuesOverdueWarn2", 5);
            int serious = _settings.GetInt("DuesOverdueSerious", 6);
            return EvaluateArrears(member, memberAllRecords, today, warn1, warn2, serious);
        }

        /// <summary>
        /// 连续未缴：从上一个已结束的完整自然月倒推（当月进行中不计）；起点不早于 JoinDate/JoinBranchDate 所在月较晚者；
        /// “/”跳过不计且不打断链条；已缴 break；未录入或未缴均计入 streak。已转出党员返回 Level="None"。
        /// </summary>
        public DuesArrearsInfo EvaluateArrears(Member member, List<DuesRecord> memberAllRecords, DateTime today,
            int warn1, int warn2, int serious)
        {
            var info = new DuesArrearsInfo();
            if (member == null || member.LeaveBranchDate.HasValue) return info;

            var byMonth = new Dictionary<string, DuesRecord>(StringComparer.Ordinal);
            if (memberAllRecords != null)
            {
                foreach (DuesRecord r in memberAllRecords)
                {
                    if (r == null) continue;
                    if (r.MemberId != 0 && member.Id != 0 && r.MemberId != member.Id) continue;
                    if (string.IsNullOrEmpty(r.YearMonth)) continue;
                    byMonth[r.YearMonth] = r;
                }
            }

            string startYm = ComputeStartMonth(member);
            string prevYm = DateHelper.AddMonths(DateHelper.ToMonthDb(today), -1);
            int streak = 0;
            bool skippedSlash = false;
            for (int i = 0; i < 600; i++)
            {
                string ym = DateHelper.AddMonths(prevYm, -i);
                if (string.CompareOrdinal(ym, startYm) < 0) break;
                DuesRecord r;
                if (byMonth.TryGetValue(ym, out r) && r != null)
                {
                    if (r.IsSlash) { skippedSlash = true; continue; } // 空缺月跳过：不计入 streak、也不打断连续链条
                    if (r.IsPaid) break;     // 已缴：连续未缴链条终止
                }
                streak++;
                info.UnpaidMonthList.Add(ym);
            }

            info.StreakMonths = streak;
            if (streak <= 0)
            {
                info.Level = "None";
                info.DisplayText = "未发现连续未缴纳党费情况。";
                return info;
            }

            if (streak >= serious) info.Level = "Serious";
            else if (streak >= warn2) info.Level = "Orange";
            else if (streak >= warn1) info.Level = "Warn";
            else info.Level = "None";

            info.DisplayText = string.Format(CultureInfo.InvariantCulture,
                "连续 {0} 个统计月份未缴纳党费（月份：{1}{2}）。请及时核实原因并催缴或按组织程序处理。",
                streak, string.Join("、", info.UnpaidMonthList.ToArray()),
                skippedSlash ? "；其中“/”空缺月份已跳过不计" : "");
            return info;
        }

        // ==================================================================
        // 内部工具
        // ==================================================================

        private static List<Member> SortMembers(List<Member> list)
        {
            var arr = list == null ? new List<Member>() : list.Where(m => m != null).ToList();
            arr.Sort(delegate(Member a, Member b)
            {
                int c = string.CompareOrdinal(a.Name ?? "", b.Name ?? "");
                return c != 0 ? c : a.Id.CompareTo(b.Id);
            });
            return arr;
        }

        private static string FormatYearMonth(int year, int month)
        {
            return year.ToString("D4", CultureInfo.InvariantCulture) + "-" + month.ToString("D2", CultureInfo.InvariantCulture);
        }

        private static bool IsYearMonthOf(string ym, int year)
        {
            if (string.IsNullOrEmpty(ym) || ym.Length != 7) return false;
            if (ym[4] != '-') return false;
            string prefix = year.ToString("D4", CultureInfo.InvariantCulture);
            return string.CompareOrdinal(ym, 0, prefix, 0, 4) == 0;
        }

        /// <summary>起算月下限：JoinDate 与 JoinBranchDate 所在月较晚者；都空 → "0001-01"。</summary>
        internal static string ComputeStartMonth(Member member)
        {
            string start = "0001-01";
            if (member == null) return start;
            if (member.JoinDate.HasValue)
            {
                string a = DateHelper.ToMonthDb(member.JoinDate.Value);
                if (string.CompareOrdinal(a, start) > 0) start = a;
            }
            if (member.JoinBranchDate.HasValue)
            {
                string b = DateHelper.ToMonthDb(member.JoinBranchDate.Value);
                if (string.CompareOrdinal(b, start) > 0) start = b;
            }
            return start;
        }
    }
}
