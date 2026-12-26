using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>
    /// 长期未参加组织生活分析（「有会月份口径 + 豁免区间」，在册判定 = LeaveBranchDate 为空）：
    /// 仅统计 Done 且 CountAsOrgLife 的适用活动；只对上月及更早的完整自然月计数；
    /// 豁免区间覆盖的月份跳过不清零不打断；无会议月份跳过；参加了至少 1 场即 break。
    /// 同时提供考勤豁免区间（AttendanceExemption）的校验与增删改查。
    /// </summary>
    public class AttendanceAnalysisService
    {
        private const string LevelNone = "None";
        private const string LevelWarn = "Warn";
        private const string LevelSerious = "Serious";
        private const string Note = "统计按有会月份口径并跳过豁免月，未扣除其他正当理由，仅供人工核查";

        private readonly DbContext _db;
        private readonly ActivityRepo _activities;
        private readonly AttendanceExemptionRepo _exemptions;
        private readonly MemberRepo _members;
        private readonly SettingsService _settings;

        public AttendanceAnalysisService(DbContext db)
            : this(db ?? new DbContext(), null, null, null)
        {
        }

        public AttendanceAnalysisService(DbContext db, ActivityRepo activities, AttendanceExemptionRepo exemptions, SettingsService settings)
        {
            _db = db ?? new DbContext();
            _activities = activities ?? new ActivityRepo(_db);
            _exemptions = exemptions ?? new AttendanceExemptionRepo(_db);
            _members = new MemberRepo(_db);
            _settings = settings ?? new SettingsService(_db);
        }

        // ==================================================================
        // 核心纯计算
        // ==================================================================

        /// <summary>阈值便捷重载：读取设置 OrgLifeWarnMonths(默认 5) / OrgLifeSeriousMonths(默认 6)。</summary>
        public AttendanceEvaluation Evaluate(Member member, List<Activity> allDoneOrgLifeActivities,
            List<AttendanceExemption> exemptions, DateTime today)
        {
            int warnMonths = _settings.GetInt("OrgLifeWarnMonths", 5);
            int seriousMonths = _settings.GetInt("OrgLifeSeriousMonths", 6);
            return Evaluate(member, allDoneOrgLifeActivities, exemptions, today, warnMonths, seriousMonths);
        }

        /// <summary>
        /// 长期未参加组织生活纯计算（不访问数据库）。
        /// allDoneOrgLifeActivities 传入前应已保证 Status='Done'、CountAsOrgLife=true 且挂载了 Attendees；
        /// exemptions 为党员本人的豁免区间列表。
        /// </summary>
        public AttendanceEvaluation Evaluate(Member member, List<Activity> allDoneOrgLifeActivities,
            List<AttendanceExemption> exemptions, DateTime today, int warnMonths, int seriousMonths)
        {
            var result = new AttendanceEvaluation { Level = LevelNone };
            if (member == null || !member.IsOnRoster)
            {
                // 已转出党员：直接返回 ShouldRemind=false，不做其他过滤
                result.DisplayText = "已转出本支部，不参与长期未参加组织生活预警。";
                return result;
            }

            // 一次线性扫描：按月统计「应到适用组织生活场次」appCount 与「实际参加场次」attCount
            var appCount = new Dictionary<string, int>(StringComparer.Ordinal);
            var attCount = new Dictionary<string, int>(StringComparer.Ordinal);
            if (allDoneOrgLifeActivities != null)
            {
                foreach (Activity act in allDoneOrgLifeActivities)
                {
                    if (act == null || act.Attendees == null) continue;
                    string ym = DateHelper.ToMonthDb(act.StartTime);
                    foreach (ActivityAttendee a in act.Attendees)
                    {
                        if (a == null) continue;
                        if (!a.MemberId.HasValue || a.MemberId.Value != member.Id) continue;
                        if (!a.ShouldAttend) continue;
                        int v;
                        appCount.TryGetValue(ym, out v);
                        appCount[ym] = v + 1;
                        if (a.IsPresent)
                        {
                            int w;
                            attCount.TryGetValue(ym, out w);
                            attCount[ym] = w + 1;
                        }
                    }
                }
            }

            string currentYm = DateHelper.ToMonthDb(today);
            int curAtt;
            result.CurrentMonthAttended = attCount.TryGetValue(currentYm, out curAtt) && curAtt >= 1;

            string startYm = DuesService.ComputeStartMonth(member);
            string prevYm = DateHelper.AddMonths(currentYm, -1);
            int missed = 0;
            for (int i = 0; i < 600; i++)
            {
                string ym = DateHelper.AddMonths(prevYm, -i);
                if (string.CompareOrdinal(ym, startYm) < 0) break;

                // 2. 豁免区间覆盖 → 跳过（不清零、不打断）
                if (IsCovered(exemptions, ym)) continue;

                // 3. 无会月份 → 跳过（不清零、不打断）
                int app;
                if (!appCount.TryGetValue(ym, out app) || app <= 0) continue;

                // 4. 该月至少参加了 1 场适用活动 → 连续链条终止
                int att;
                if (attCount.TryGetValue(ym, out att) && att >= 1) break;

                // 5. 应有会但未参加
                missed++;
                result.MissedMonthList.Add(ym);
            }

            result.MissedMonths = missed;
            if (missed >= seriousMonths) result.Level = LevelSerious;
            else if (missed >= warnMonths) result.Level = LevelWarn;
            else result.Level = LevelNone;

            if (missed > 0)
            {
                result.DisplayText = string.Format(CultureInfo.InvariantCulture,
                    "连续 {0} 个有会月份未参加组织生活（月份：{1}；{2}）。请及时核实原因并提醒其参加组织生活。",
                    missed, string.Join("、", result.MissedMonthList.ToArray()), Note);
            }
            else
            {
                result.DisplayText = "未发现长期未参加组织生活情况（" + Note + "）。";
            }
            return result;
        }

        /// <summary>按党员 Id 查库计算（活动取 GetDoneOrgLifeAll 已挂 Attendees；豁免取该党员全部区间；阈值读设置）。</summary>
        public AttendanceEvaluation EvaluateForMember(long memberId, DateTime today)
        {
            Member member = _members.GetById(memberId);
            if (member == null)
            {
                return new AttendanceEvaluation { Level = LevelNone, DisplayText = "党员档案不存在或已被删除。" };
            }
            return EvaluateForMember(member, today);
        }

        /// <summary>按已加载的党员对象查库计算。</summary>
        public AttendanceEvaluation EvaluateForMember(Member member, DateTime today)
        {
            if (member == null || !member.IsOnRoster)
            {
                return Evaluate(member, new List<Activity>(), new List<AttendanceExemption>(), today, 1, 1);
            }
            List<Activity> acts = _activities.GetDoneOrgLifeAll() ?? new List<Activity>();
            List<AttendanceExemption> exs = GetExemptions(member.Id);
            int warnMonths = _settings.GetInt("OrgLifeWarnMonths", 5);
            int seriousMonths = _settings.GetInt("OrgLifeSeriousMonths", 6);
            return Evaluate(member, acts, exs, today, warnMonths, seriousMonths);
        }

        private static bool IsCovered(List<AttendanceExemption> exemptions, string ym)
        {
            if (exemptions == null) return false;
            foreach (AttendanceExemption ex in exemptions)
            {
                if (ex != null && ex.IsMonthCovered(ym)) return true;
            }
            return false;
        }

        // ==================================================================
        // 考勤豁免区间维护（ExemptionManageForm 使用）
        // ==================================================================

        public List<AttendanceExemption> GetExemptions(long memberId)
        {
            List<AttendanceExemption> list = _exemptions.GetByMember(memberId);
            return list ?? new List<AttendanceExemption>();
        }

        public List<AttendanceExemption> GetAllExemptions()
        {
            List<AttendanceExemption> list = _exemptions.GetAll();
            return list ?? new List<AttendanceExemption>();
        }

        /// <summary>解析 DatePicker 显示文本为 yyyy-MM（接受 2026-03 / 2026-3 / 2026年3月，及完整日期取年月）。无法解析返回 ""。</summary>
        public static string NormalizeMonthText(string input)
        {
            string s = (input ?? "").Trim();
            if (s.Length == 0) return "";
            string[] formats = { "yyyy-MM", "yyyy-M", "yyyy/MM", "yyyy/M", "yyyy年M月", "yyyy年MM月", "yyyy-MM-dd", "yyyy-M-d", "yyyy/MM/dd", "yyyy/M/d" };
            DateTime dt;
            if (DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                return DateHelper.ToMonthDb(dt);
            if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                return DateHelper.ToMonthDb(dt);
            return "";
        }

        /// <summary>校验豁免区间（不修改 e，不访问数据库）：起止月均为合法 yyyy-MM（止月可空 = 长期）、起月 ≤ 止月、原因必填。</summary>
        public void ValidateExemption(AttendanceExemption e, out List<string> errors)
        {
            errors = new List<string>();
            if (e == null) { errors.Add("豁免区间不能为空。"); return; }
            string start = NormalizeMonthText(e.StartMonth);
            if (start.Length == 0) errors.Add("豁免起始月不能为空，格式应为 yyyy-MM。");
            string endRaw = (e.EndMonth ?? "").Trim();
            string end = "";
            if (endRaw.Length > 0)
            {
                end = NormalizeMonthText(endRaw);
                if (end.Length == 0) errors.Add("豁免截止月格式无效，应为 yyyy-MM（长期豁免请留空）。");
            }
            if (start.Length > 0 && end.Length > 0 && string.CompareOrdinal(start, end) > 0)
                errors.Add("豁免起始月不能晚于截止月，请核对。");
            if (string.IsNullOrWhiteSpace(e.Reason)) errors.Add("豁免原因不能为空。");
            if (e.MemberId <= 0) errors.Add("缺少党员编号，无法保存豁免区间。");
        }

        /// <summary>新增豁免区间，返回新 Id。校验失败抛 BusinessException。</summary>
        public long InsertExemption(AttendanceExemption e)
        {
            List<string> errors;
            ValidateExemption(e, out errors);
            if (errors.Count > 0) throw new BusinessException(MemberService.JoinErrors(errors));
            Member m = _members.GetById(e.MemberId);
            if (m == null) throw new BusinessException("党员档案不存在或已被删除，无法添加豁免区间。");

            e.StartMonth = NormalizeMonthText(e.StartMonth);
            string end = NormalizeMonthText(e.EndMonth);
            e.EndMonth = end.Length == 0 ? null : end;
            e.Reason = (e.Reason ?? "").Trim();
            int id = _exemptions.Insert(e);
            if (id > 0) e.Id = id;
            Logger.Info("新增考勤豁免：党员Id=" + e.MemberId.ToString(CultureInfo.InvariantCulture) + "，起月=" + e.StartMonth +
                        "，止月=" + (e.EndMonth ?? "长期"));
            return e.Id;
        }

        /// <summary>修改豁免区间。校验失败或记录不存在抛 BusinessException。</summary>
        public void UpdateExemption(AttendanceExemption e)
        {
            List<string> errors;
            ValidateExemption(e, out errors);
            if (errors.Count > 0) throw new BusinessException(MemberService.JoinErrors(errors));
            if (e.Id <= 0) throw new BusinessException("缺少豁免记录编号，无法保存。");
            bool exists = GetAllExemptions().Any(x => x != null && x.Id == e.Id);
            if (!exists) throw new BusinessException("该考勤豁免记录不存在或已被删除。");

            e.StartMonth = NormalizeMonthText(e.StartMonth);
            string end = NormalizeMonthText(e.EndMonth);
            e.EndMonth = end.Length == 0 ? null : end;
            e.Reason = (e.Reason ?? "").Trim();
            _exemptions.Update(e);
            Logger.Info("修改考勤豁免：Id=" + e.Id.ToString(CultureInfo.InvariantCulture) + "，起月=" + e.StartMonth +
                        "，止月=" + (e.EndMonth ?? "长期"));
        }

        /// <summary>保存：Id≤0 新增，否则修改。返回豁免记录 Id。</summary>
        public long SaveExemption(AttendanceExemption e)
        {
            if (e == null) throw new BusinessException("豁免区间不能为空。");
            if (e.Id <= 0) return InsertExemption(e);
            UpdateExemption(e);
            return e.Id;
        }

        /// <summary>删除豁免区间。</summary>
        public void DeleteExemption(long id)
        {
            if (id <= 0) throw new BusinessException("缺少豁免记录编号，无法删除。");
            bool exists = GetAllExemptions().Any(x => x != null && x.Id == id);
            if (!exists) throw new BusinessException("该考勤豁免记录不存在或已被删除。");
            _exemptions.Delete(id);
            Logger.Info("删除考勤豁免：Id=" + id.ToString(CultureInfo.InvariantCulture));
        }
    }
}
