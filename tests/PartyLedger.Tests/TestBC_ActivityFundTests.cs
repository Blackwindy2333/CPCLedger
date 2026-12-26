using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Services;
using PartyLedger.Utils;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// B 组（计划 §14.2 第 21–30 条）：会议活动 / 支委会 / 民主评议 / 活动类型字典；
    /// C 组（第 31–40 条）：经费两类账、收支校验、余额、超结余警告、历年/当年结余公式、关联活动与党费实时一致。
    /// </summary>
    public class TestBC_ActivityFundTests
    {
        private static int _seq;

        // ================================================================ 共用辅助

        private static string NextIdCard()
        {
            int n = Interlocked.Increment(ref _seq);
            return "33010119900101" + n.ToString("D4", CultureInfo.InvariantCulture);
        }

        private static Member AddMember(MemberService ms, string name, DateTime? leaveBranchDate = null)
        {
            var m = new Member
            {
                Name = name,
                IdCard = NextIdCard(),
                JoinDate = new DateTime(2019, 7, 1),
                JoinBranchDate = new DateTime(2020, 1, 10),
                LeaveBranchDate = leaveBranchDate
            };
            long id = ms.Save(m);
            Assert.True(id > 0, "新增党员失败：" + name);
            return ms.GetById(id);
        }

        private static Activity NewActivity(string typeCode, string status, string title, DateTime start)
        {
            return new Activity
            {
                TypeCode = typeCode,
                Title = title,
                Status = status,
                StartTime = start,
                EndTime = start.AddHours(2),
                Location = "党员活动室",
                HostName = "支部书记",
                RecorderName = "组织委员",
                TeacherName = "支部书记",
                CountAsOrgLife = typeCode != ActivityTypes.BranchCommittee,
                Content = "会议主要内容记录。"
            };
        }

        private static ActivityAttendee Att(Member m, bool shouldAttend, bool present, string absenceReason)
        {
            return new ActivityAttendee
            {
                MemberId = m.Id,
                MemberName = m.Name,
                ShouldAttend = shouldAttend,
                IsPresent = present,
                AbsenceReason = absenceReason ?? ""
            };
        }

        private static List<ActivityAttendee> AllPresent(params Member[] members)
        {
            var list = new List<ActivityAttendee>();
            foreach (Member m in members) list.Add(Att(m, true, true, ""));
            return list;
        }

        private static FundTransaction Tx(FundService fs, string fundType, string direction, decimal amount, DateTime bizDate, string summary)
        {
            List<FundCategory> cats = fs.GetDefaultCategories(fundType, direction);
            Assert.True(cats.Count > 0, "缺少默认启用分类：" + fundType + "/" + direction);
            FundCategory cat = cats[0];
            return new FundTransaction
            {
                FundType = fundType,
                Direction = direction,
                CategoryId = cat.Id,
                CategoryNameSnapshot = cat.Name,
                Summary = summary,
                Amount = amount,
                BizDate = bizDate,
                VoucherNo = "记-001",
                HandlerName = "经手人",
                ApproverName = "支部书记",
                VoucherCount = 2
            };
        }

        private static void SetOpenings(SettingsService settings, decimal jg, decimal df)
        {
            settings.Set(AppSettingKeys.OpeningBalanceJG, jg.ToString(CultureInfo.InvariantCulture));
            settings.Set(AppSettingKeys.OpeningBalanceDF, df.ToString(CultureInfo.InvariantCulture));
        }

        private static void AssertIndicators(FundBalanceIndicators ind, decimal carryIn, decimal yearIncome, decimal yearExpense, decimal yearNet, decimal yearEndTotal)
        {
            Assert.NotNull(ind);
            Assert.Equal(carryIn, ind.CarryIn);
            Assert.Equal(yearIncome, ind.YearIncome);
            Assert.Equal(yearExpense, ind.YearExpense);
            Assert.Equal(yearNet, ind.YearNet);
            Assert.Equal(yearEndTotal, ind.YearEndTotal);
            Assert.Equal(ind.CarryIn + ind.YearNet, ind.YearEndTotal);
        }

        private sealed class FlowSpec
        {
            public string FundType;
            public string Direction;
            public string Date;
            public decimal Amount;
            public string Summary;
        }

        private static List<FlowSpec> ThreeYearFlows()
        {
            return new List<FlowSpec>
            {
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.In, Date = "2024-03-01", Amount = 500m, Summary = "2024年党建拨款" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.Out, Date = "2024-07-01", Amount = 200m, Summary = "2024年学习资料" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.In, Date = "2025-01-01", Amount = 100m, Summary = "2025年年初拨款" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.Out, Date = "2025-06-15", Amount = 300m, Summary = "2025年活动支出" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.In, Date = "2025-12-31", Amount = 50m, Summary = "2025年末追加拨款" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.Out, Date = "2026-01-01", Amount = 20m, Summary = "2026年元旦活动" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.In, Date = "2026-05-20", Amount = 400m, Summary = "2026年党建拨款" },
                new FlowSpec { FundType = FundTypes.JG, Direction = FundDirections.Out, Date = "2026-12-31", Amount = 70m, Summary = "2026年末支出" },
                new FlowSpec { FundType = FundTypes.DF, Direction = FundDirections.In, Date = "2025-03-10", Amount = 20m, Summary = "2025年党费收入" },
                new FlowSpec { FundType = FundTypes.DF, Direction = FundDirections.Out, Date = "2026-02-01", Amount = 10m, Summary = "2026年党费支出" }
            };
        }

        private static List<FundTransaction> SeedFlows(FundService fs, SettingsService settings, List<FlowSpec> flows)
        {
            SetOpenings(settings, 1000m, 50m);
            var saved = new List<FundTransaction>();
            foreach (FlowSpec f in flows)
            {
                DateTime bizDate = DateTime.ParseExact(f.Date, "yyyy-MM-dd", CultureInfo.InvariantCulture);
                long id = fs.Save(Tx(fs, f.FundType, f.Direction, f.Amount, bizDate, f.Summary));
                Assert.True(id > 0, "保存流水失败：" + f.Summary);
                saved.Add(fs.GetTransaction(id));
            }
            return saved;
        }

        // ================================================================ B 组：会议活动 / 支委会 / 民主评议 / 类型字典

        [Fact]
        public void T21_会议硬校验_已开展正文与缺席原因必填_计划阶段仅警告()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "赵一");
                Member m2 = AddMember(ms, "赵二");
                DateTime st = new DateTime(2026, 5, 10, 9, 0, 0);

                Activity a = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "党课硬校验", st);
                a.Content = "";
                a.Attendees = new List<ActivityAttendee> { Att(m1, true, true, "") };
                List<string> errors;
                List<string> warnings;
                Assert.False(acts.Validate(a, out errors, out warnings), "已开展但正文为空应校验失败");
                Assert.Contains(errors, e => e.Contains("主要内容"));
                BusinessException ex = Assert.Throws<BusinessException>(() => { acts.SaveActivity(a); });
                Assert.Contains("主要内容", ex.Message);
                Assert.Equal(0, acts.GetActivities().Count);

                a.Content = "本次党课主要内容：学习党章。";
                a.Attendees = new List<ActivityAttendee> { Att(m1, true, true, ""), Att(m2, true, false, "") };
                Assert.False(acts.Validate(a, out errors, out warnings), "已开展但应到未到未填缺席原因应校验失败");
                Assert.Contains(errors, e => e.Contains("缺席原因"));
                Assert.Throws<BusinessException>(() => { acts.SaveActivity(a); });
                Assert.Equal(0, acts.GetActivities().Count);

                Activity plan = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Plan, "计划中的党课", st.AddDays(1));
                plan.Content = "";
                plan.Attendees = new List<ActivityAttendee> { Att(m1, true, true, ""), Att(m2, true, false, "") };
                Assert.True(acts.Validate(plan, out errors, out warnings), "计划阶段缺席原因缺失只应警告：" + string.Join(";", errors.ToArray()));
                Assert.Empty(errors);
                Assert.Contains(warnings, w => w.Contains("缺席原因"));
                long id = acts.SaveActivity(plan);
                Assert.True(id > 0);
                Activity loaded = acts.GetActivity(id);
                Assert.NotNull(loaded);
                Assert.Equal(ActivityStatus.Plan, loaded.Status);
                Assert.Equal("", loaded.Content ?? "");
                Assert.False(loaded.Attendees.First(x => x.MemberId == m2.Id).IsPresent);
            }
        }

        [Fact]
        public void T22_出席人数公式_不计应到且实到时三数独立()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "甲");
                Member m2 = AddMember(ms, "乙");
                Member m3 = AddMember(ms, "丙");
                Activity a = NewActivity(ActivityTypes.BranchAssembly, ActivityStatus.Done, "出席人数公式", new DateTime(2026, 5, 12, 9, 0, 0));
                a.ExpectedAdjustNote = "上级党委派员列席，不计应到";
                a.Attendees = new List<ActivityAttendee>
                {
                    Att(m1, true, true, ""),
                    Att(m2, true, false, "病假"),
                    Att(m3, false, true, ""),
                    new ActivityAttendee { MemberId = null, MemberName = "列席群众", ShouldAttend = false, IsPresent = true, AbsenceReason = "" }
                };
                Assert.Equal(2, a.ExpectedCount);
                Assert.Equal(2, a.ActualCount);
                Assert.Equal(1, a.AbsentCount);
                Assert.True(a.AbsentCount >= 0);

                long id = acts.SaveActivity(a);
                Activity loaded = acts.GetActivity(id);
                Assert.NotNull(loaded);
                Assert.Equal(2, loaded.ExpectedCount);   // 甲 + 乙
                Assert.Equal(2, loaded.ActualCount);     // 甲 + 丙（不计应到但实到）
                Assert.Equal(1, loaded.AbsentCount);     // 仅乙；不能写成 应到-实到
                Assert.Equal(0, loaded.ExpectedCount - loaded.ActualCount);
                Assert.NotEqual(loaded.AbsentCount, loaded.ExpectedCount - loaded.ActualCount);
                Assert.Equal(4, loaded.Attendees.Count);
            }
        }

        [Fact]
        public void T23_在册党员一键带入_缺席不覆盖不重复_已转出不带入()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "王一");
                Member m2 = AddMember(ms, "王二");
                Member m3 = AddMember(ms, "王转出", new DateTime(2025, 12, 31));

                Activity draft = NewActivity(ActivityTypes.BranchAssembly, ActivityStatus.Plan, "在册党员带入去重", new DateTime(2026, 5, 15, 9, 0, 0));
                draft.Attendees = new List<ActivityAttendee> { Att(m1, true, false, "外出学习") };

                int added1 = acts.BuildDefaultAttendees(draft);
                Assert.Equal(1, added1);
                Assert.Equal(2, draft.Attendees.Count);
                Assert.Equal(1, draft.Attendees.Count(x => x.MemberId == m1.Id));
                ActivityAttendee keep1 = draft.Attendees.First(x => x.MemberId == m1.Id);
                Assert.False(keep1.IsPresent);
                Assert.Equal("外出学习", keep1.AbsenceReason);
                Assert.True(keep1.ShouldAttend);
                Assert.False(draft.Attendees.Any(x => x.MemberId == m3.Id));
                ActivityAttendee added2 = draft.Attendees.First(x => x.MemberId == m2.Id);
                Assert.True(added2.ShouldAttend);
                Assert.True(added2.IsPresent);
                Assert.Equal("王二", added2.MemberName);

                int addedAgain = acts.BuildDefaultAttendees(draft);
                Assert.Equal(0, addedAgain);
                Assert.Equal(2, draft.Attendees.Count);
                Assert.Equal(1, draft.Attendees.Count(x => x.MemberId == m2.Id));

                long aid = acts.SaveActivity(draft);
                Activity loaded = acts.GetActivity(aid);
                Assert.Equal(2, loaded.Attendees.Count);
                Assert.False(loaded.Attendees.First(x => x.MemberId == m1.Id).IsPresent);
                Assert.Equal("外出学习", loaded.Attendees.First(x => x.MemberId == m1.Id).AbsenceReason);
                Assert.False(loaded.Attendees.Any(x => x.MemberId == m3.Id));
            }
        }

        [Fact]
        public void T24_支委名单解析_顿号逗号换行去重保序()
        {
            List<string> names = CommitteeMemberNamesHelper.Parse("张三\n李四、王五，张三, \n李四");
            Assert.Equal(new[] { "张三", "李四", "王五" }, names.ToArray());
            Assert.Empty(CommitteeMemberNamesHelper.Parse(null));
            Assert.Empty(CommitteeMemberNamesHelper.Parse("  "));
            Assert.Empty(CommitteeMemberNamesHelper.Parse("、、，,\n"));
        }

        [Fact]
        public void T25_支委名单一键带入_唯一匹配才带入_缺失与重名()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var settings = new SettingsService(env.Db);
                settings.Set(AppSettingKeys.BranchCommitteeMembers, "张三\n李四\n王五\n赵六");

                Member zhangActive = AddMember(ms, "张三");
                AddMember(ms, "张三", new DateTime(2025, 1, 31));           // 已转出同名，不参与匹配
                AddMember(ms, "王五");
                AddMember(ms, "王五");                                       // 两名在册同名 → 重名不带入
                AddMember(ms, "赵六", new DateTime(2025, 6, 30));           // 仅已转出 → 缺失
                // 李四未建档

                Assert.Equal(new[] { "张三", "李四", "王五", "赵六" }, acts.GetCommitteeMemberNames().ToArray());

                Activity draft = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Plan, "支委名单带入", new DateTime(2026, 5, 20, 9, 0, 0));
                CommitteeBuildResult r = acts.BuildCommitteeAttendees(draft);
                Assert.Equal(new[] { "张三" }, r.AddedNames.ToArray());
                Assert.Equal(new[] { "李四", "赵六" }, r.MissingNames.ToArray());
                Assert.Equal(new[] { "王五" }, r.AmbiguousNames.ToArray());
                Assert.Equal(0, r.SkippedExisting);
                Assert.Equal(1, draft.Attendees.Count);
                ActivityAttendee att = draft.Attendees[0];
                Assert.Equal(zhangActive.Id, att.MemberId);
                Assert.Equal("张三", att.MemberName);
                Assert.True(att.ShouldAttend);
                Assert.Equal("张三", att.MemberName);

                string msg = acts.FormatCommitteeBuildMessage(r);
                Assert.Contains("已按支委名单带入 1 人（跳过已在名单中 0 人）", msg);
                Assert.Contains("李四", msg);
                Assert.Contains("王五", msg);
                Assert.Contains("赵六", msg);
                Assert.Contains("未在设置中维护支委委员名单", acts.FormatCommitteeBuildMessage(new CommitteeBuildResult()));

                CommitteeBuildResult r2 = acts.BuildCommitteeAttendees(draft);
                Assert.Empty(r2.AddedNames);
                Assert.Equal(1, r2.SkippedExisting);
                Assert.Equal(new[] { "李四", "赵六" }, r2.MissingNames.ToArray());
                Assert.Equal(new[] { "王五" }, r2.AmbiguousNames.ToArray());
                Assert.Equal(1, draft.Attendees.Count);
            }
        }

        [Fact]
        public void T26_支委会双菜单过滤()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "周一");

                Activity c1 = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "支委会一", new DateTime(2026, 3, 5, 9, 0, 0));
                c1.Attendees = AllPresent(m1);
                long cid1 = acts.SaveActivity(c1);
                Activity c2 = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "支委会二", new DateTime(2026, 3, 20, 9, 0, 0));
                c2.Attendees = AllPresent(m1);
                long cid2 = acts.SaveActivity(c2);
                Activity n1 = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "专题党课一", new DateTime(2026, 3, 10, 9, 0, 0));
                n1.Attendees = AllPresent(m1);
                long nid1 = acts.SaveActivity(n1);
                Activity n2 = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "专题党课二", new DateTime(2026, 3, 25, 9, 0, 0));
                n2.Attendees = AllPresent(m1);
                long nid2 = acts.SaveActivity(n2);

                List<Activity> committees = acts.GetCommitteeMeetings();
                Assert.Equal(2, committees.Count);
                Assert.All(committees, c => Assert.Equal(ActivityTypes.BranchCommittee, c.TypeCode));
                Assert.True(committees.Any(c => c.Id == cid1));
                Assert.True(committees.Any(c => c.Id == cid2));
                Assert.False(committees.Any(c => c.Id == nid1 || c.Id == nid2));

                List<Activity> normal = acts.GetActivities();
                Assert.Equal(2, normal.Count);
                Assert.All(normal, a => Assert.NotEqual(ActivityTypes.BranchCommittee, a.TypeCode));
                Assert.True(normal.Any(a => a.Id == nid1));
                Assert.True(normal.Any(a => a.Id == nid2));
                Assert.False(normal.Any(a => a.Id == cid1 || a.Id == cid2));

                List<Activity> all = acts.GetActivities(null, null, ActivityService.AllIncludeCommittee);
                Assert.Equal(4, all.Count);
                Assert.Equal(2, all.Count(a => a.TypeCode == ActivityTypes.BranchCommittee));
                Assert.True(all.Any(a => a.Id == cid1));
                Assert.True(all.Any(a => a.Id == cid2));
                Assert.True(all.Any(a => a.Id == nid1));
                Assert.True(all.Any(a => a.Id == nid2));

                Assert.DoesNotContain(acts.GetActivityTypeFilterOptions(), t => t.TypeCode == ActivityTypes.BranchCommittee);
            }
        }

        [Fact]
        public void T27_支委专属字段存取_多行中文逐字相等()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "吴一");

                Activity a = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "支委专属字段", new DateTime(2026, 4, 2, 9, 0, 0));
                a.CountAsOrgLife = false;
                a.Topics = "研究党员发展工作";
                a.Decision = "同意按程序接收为预备党员。";
                string duty = "一、审议发展党员工作：\n一是……\n二是……";
                string note = "会后由组织委员跟踪落实，\n下次支委会通报进展。";
                a.DutyAndDeadline = duty;
                a.ImplementationNote = note;
                a.Attendees = AllPresent(m1);

                long id = acts.SaveActivity(a);
                Activity loaded = acts.GetActivity(id);
                Assert.NotNull(loaded);
                Assert.Equal(duty, loaded.DutyAndDeadline);
                Assert.Equal(note, loaded.ImplementationNote);
                Assert.Equal("同意按程序接收为预备党员。", loaded.Decision);
                Assert.Equal("研究党员发展工作", loaded.Topics);
                Assert.False(loaded.CountAsOrgLife);
                Assert.Equal(ActivityTypes.BranchCommittee, loaded.TypeCode);

                // 支委默认不计组织生活的来源：内置类型字典 DefaultCountAsOrgLife=false
                ActivityTypeDict bt = acts.GetActivityTypeByCode(ActivityTypes.BranchCommittee);
                Assert.NotNull(bt);
                Assert.False(bt.DefaultCountAsOrgLife);
                ActivityTypeDict ba = acts.GetActivityTypeByCode(ActivityTypes.BranchAssembly);
                Assert.NotNull(ba);
                Assert.True(ba.DefaultCountAsOrgLife);
            }
        }

        [Fact]
        public void T28_删除会议保护收支_党建与党费两笔均保留且解绑()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var fs = new FundService(env.Db);
                Member m1 = AddMember(ms, "李一");

                Activity normal = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "待删除普通会议", new DateTime(2026, 4, 10, 9, 0, 0));
                normal.Attendees = AllPresent(m1);
                long nid = acts.SaveActivity(normal);

                Activity committee = NewActivity(ActivityTypes.BranchCommittee, ActivityStatus.Done, "待删除支委会", new DateTime(2026, 4, 11, 9, 0, 0));
                committee.Attendees = AllPresent(m1);
                long cid = acts.SaveActivity(committee);

                FundTransaction tJg1 = Tx(fs, FundTypes.JG, FundDirections.Out, 120m, new DateTime(2026, 4, 1), "会议资料印刷费");
                tJg1.ActivityId = nid;
                long jg1 = fs.Save(tJg1);
                FundTransaction tDf1 = Tx(fs, FundTypes.DF, FundDirections.Out, 30m, new DateTime(2026, 4, 1), "党费列支会议用品");
                tDf1.ActivityId = nid;
                long df1 = fs.Save(tDf1);
                FundTransaction tJg2 = Tx(fs, FundTypes.JG, FundDirections.Out, 88m, new DateTime(2026, 4, 2), "支委会资料费");
                tJg2.ActivityId = cid;
                long jg2 = fs.Save(tJg2);
                FundTransaction tDf2 = Tx(fs, FundTypes.DF, FundDirections.Out, 12.5m, new DateTime(2026, 4, 2), "支委会党费支出");
                tDf2.ActivityId = cid;
                long df2 = fs.Save(tDf2);

                decimal before = fs.GetCurrentBalance();
                Assert.Equal(2, fs.GetTransactionsForActivity(nid).Count);
                Assert.Equal(2, fs.GetTransactionsForActivity(cid).Count);

                acts.DeleteActivity(nid);
                acts.DeleteActivity(cid);

                Assert.Null(acts.GetActivity(nid));
                Assert.Null(acts.GetActivity(cid));
                Assert.Equal(0, fs.GetTransactionsForActivity(nid).Count);
                Assert.Equal(0, fs.GetTransactionsForActivity(cid).Count);

                var expect = new Dictionary<long, string[]>
                {
                    { jg1, new[] { FundTypes.JG, FundDirections.Out, "120", "会议资料印刷费" } },
                    { df1, new[] { FundTypes.DF, FundDirections.Out, "30", "党费列支会议用品" } },
                    { jg2, new[] { FundTypes.JG, FundDirections.Out, "88", "支委会资料费" } },
                    { df2, new[] { FundTypes.DF, FundDirections.Out, "12.5", "支委会党费支出" } }
                };
                foreach (KeyValuePair<long, string[]> kv in expect)
                {
                    FundTransaction t = fs.GetTransaction(kv.Key);
                    Assert.NotNull(t);
                    Assert.Null(t.ActivityId);
                    Assert.Equal(kv.Value[0], t.FundType);
                    Assert.Equal(kv.Value[1], t.Direction);
                    Assert.Equal(decimal.Parse(kv.Value[2], CultureInfo.InvariantCulture), t.Amount);
                    Assert.Equal(kv.Value[3], t.Summary);
                    Assert.True(string.IsNullOrEmpty(t.ActivityTitle));
                }
                Assert.Equal(before, fs.GetCurrentBalance());
                Assert.Equal(4, fs.GetTransactions().Count);
                Assert.Equal(0, new ActivityAttendeeRepo(env.Db).GetByActivity(nid).Count);
            }
        }

        [Fact]
        public void T29_民主评议规则_非评议类型与非法等次抛异常_四档等次保存可查()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "郑一");
                Member m2 = AddMember(ms, "郑二");
                Member m3 = AddMember(ms, "郑三");
                Member m4 = AddMember(ms, "郑四");
                DateTime st = new DateTime(2026, 12, 10, 9, 0, 0);

                // ① 非民主评议类型带评议记录 → 抛异常
                Activity non = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "非评议活动", st);
                non.Attendees = AllPresent(m1);
                non.Reviews = new List<DemocraticReview>
                {
                    new DemocraticReview { MemberId = m1.Id, MemberName = m1.Name, Grade = ReviewGrades.All[0] }
                };
                BusinessException exNon = Assert.Throws<BusinessException>(() => { acts.SaveActivity(non); });
                Assert.Contains("民主评议", exNon.Message);

                // ② 空等次 / 非法等次 → 抛异常
                Activity bad = NewActivity(ActivityTypes.DemocraticReview, ActivityStatus.Done, "非法等次", st);
                bad.Attendees = AllPresent(m1, m2, m3, m4);
                bad.Reviews = new List<DemocraticReview>
                {
                    new DemocraticReview { MemberId = m1.Id, MemberName = m1.Name, Grade = "" }
                };
                BusinessException exEmpty = Assert.Throws<BusinessException>(() => { acts.SaveActivity(bad); });
                Assert.Contains("等次", exEmpty.Message);

                bad.Reviews[0].Grade = "特优";
                BusinessException exBad = Assert.Throws<BusinessException>(() => { acts.SaveActivity(bad); });
                Assert.Contains("特优", exBad.Message);

                Assert.Equal(0, acts.GetActivities(null, null, ActivityService.AllIncludeCommittee).Count);

                // ③ 四档等次正常保存与查询
                Activity review = NewActivity(ActivityTypes.DemocraticReview, ActivityStatus.Done, "2026年度民主评议党员", st);
                review.Attendees = AllPresent(m1, m2, m3, m4);
                review.Reviews = new List<DemocraticReview>
                {
                    new DemocraticReview { MemberId = m1.Id, MemberName = m1.Name, Grade = ReviewGrades.All[0], ExcellentVotes = 3, QualifiedVotes = 0, BasicQualifiedVotes = 0, UnqualifiedVotes = 0, Opinion = "同意" },
                    new DemocraticReview { MemberId = m2.Id, MemberName = m2.Name, Grade = ReviewGrades.All[1], ExcellentVotes = 0, QualifiedVotes = 2, BasicQualifiedVotes = 0, UnqualifiedVotes = 0, Opinion = "同意" },
                    new DemocraticReview { MemberId = m3.Id, MemberName = m3.Name, Grade = ReviewGrades.All[2], ExcellentVotes = 0, QualifiedVotes = 0, BasicQualifiedVotes = 1, UnqualifiedVotes = 0, Opinion = "同意" },
                    new DemocraticReview { MemberId = m4.Id, MemberName = m4.Name, Grade = ReviewGrades.All[3], ExcellentVotes = 0, QualifiedVotes = 0, BasicQualifiedVotes = 0, UnqualifiedVotes = 4, Opinion = "同意" }
                };
                long rid = acts.SaveActivity(review);
                Assert.True(rid > 0);
                Activity loaded = acts.GetActivity(rid);
                Assert.NotNull(loaded);
                Assert.Equal(4, loaded.Reviews.Count);
                foreach (Member m in new[] { m1, m2, m3, m4 })
                {
                    DemocraticReview r = loaded.Reviews.First(x => x.MemberId == m.Id);
                    Assert.Equal("同意", r.Opinion);
                }
                Assert.Equal(ReviewGrades.All[0], loaded.Reviews.First(x => x.MemberId == m1.Id).Grade);
                Assert.Equal(ReviewGrades.All[1], loaded.Reviews.First(x => x.MemberId == m2.Id).Grade);
                Assert.Equal(ReviewGrades.All[2], loaded.Reviews.First(x => x.MemberId == m3.Id).Grade);
                Assert.Equal(ReviewGrades.All[3], loaded.Reviews.First(x => x.MemberId == m4.Id).Grade);

                var dr = new DemocraticReviewRepo(env.Db);
                List<DemocraticReview> byM2 = dr.GetByMember(m2.Id);
                Assert.Equal(1, byM2.Count);
                Assert.Equal(ReviewGrades.All[1], byM2[0].Grade);
                Assert.Equal(rid, byM2[0].ActivityId);
                Assert.Equal("2026年度民主评议党员", byM2[0].ActivityTitle);
                List<DemocraticReview> byM4 = dr.GetByMember(m4.Id);
                Assert.Equal(1, byM4.Count);
                Assert.Equal(ReviewGrades.All[3], byM4[0].Grade);
                List<DemocraticReview> byM3 = dr.GetByMember(m3.Id);
                Assert.Equal(1, byM3.Count);
                Assert.Equal(rid, byM3[0].ActivityId);
            }
        }

        [Fact]
        public void T30_活动类型字典保护_内置与被引用不可删_停用后历史可读()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                Member m1 = AddMember(ms, "冯一");

                // ① 内置类型不可删
                BusinessException exBuiltin = Assert.Throws<BusinessException>(() => { acts.DeleteActivityType(ActivityTypes.PartyLecture); });
                Assert.Contains("内置", exBuiltin.Message);
                Assert.Contains("停用", exBuiltin.Message);
                Assert.Throws<BusinessException>(() => { new ActivityTypeDictRepo(env.Db).DeleteIfUnused(ActivityTypes.PartyLecture); });

                // ② 新增自定义类型
                string code = acts.SaveActivityType(new ActivityTypeDict { TypeName = "志愿服务", DefaultCountAsOrgLife = false, Remark = "测试" });
                Assert.False(string.IsNullOrEmpty(code));
                Assert.True(code.StartsWith("Custom_", StringComparison.Ordinal), "自定义类型编码应以 Custom_ 开头，实际：" + code);
                ActivityTypeDict t = acts.GetActivityTypeByCode(code);
                Assert.NotNull(t);
                Assert.False(t.IsBuiltin);
                Assert.True(t.IsActive);
                Assert.Equal("志愿服务", t.TypeName);
                Assert.False(t.DefaultCountAsOrgLife);

                // ③ 被活动引用的自定义类型不可删
                Activity a = NewActivity(code, ActivityStatus.Done, "志愿服务活动", new DateTime(2026, 6, 1, 9, 0, 0));
                a.CountAsOrgLife = false;
                a.Attendees = AllPresent(m1);
                long aid = acts.SaveActivity(a);
                Assert.Equal("志愿服务", acts.GetActivity(aid).TypeName);
                BusinessException exUsed = Assert.Throws<BusinessException>(() => { acts.DeleteActivityType(code); });
                Assert.Contains("不能删除", exUsed.Message);
                Assert.Contains("停用", exUsed.Message);
                Assert.Throws<BusinessException>(() => { new ActivityTypeDictRepo(env.Db).DeleteIfUnused(code); });

                // ④ 停用后历史活动仍可读、列表可查
                acts.SetActivityTypeActive(code, false);
                ActivityTypeDict disabled = acts.GetActivityTypeByCode(code);
                Assert.NotNull(disabled);
                Assert.False(disabled.IsActive);
                Activity historical = acts.GetActivity(aid);
                Assert.NotNull(historical);
                Assert.Equal("志愿服务活动", historical.Title);
                Assert.Equal(code, historical.TypeCode);
                Assert.Contains(acts.GetActivities(null, null, ActivityService.AllIncludeCommittee), x => x.Id == aid);
                Assert.DoesNotContain(acts.GetActivityTypes(true), x => x.TypeCode == code);
                Assert.Contains(acts.GetActivityTypes(false), x => x.TypeCode == code);

                // ⑤ 停用类型不能用于新活动
                Activity fresh = NewActivity(code, ActivityStatus.Plan, "停用类型新活动", new DateTime(2026, 6, 2, 9, 0, 0));
                fresh.Attendees = AllPresent(m1);
                List<string> errors;
                List<string> warnings;
                Assert.False(acts.Validate(fresh, out errors, out warnings), "停用类型的新活动应校验失败");
                Assert.Contains(errors, e => e.Contains("停用"));
                Assert.Throws<BusinessException>(() => { acts.SaveActivity(fresh); });

                // ⑥ 历史活动保留原类型仍可编辑保存
                historical.Title = "志愿服务活动（补充记录）";
                acts.SaveActivity(historical);
                Assert.Equal("志愿服务活动（补充记录）", acts.GetActivity(aid).Title);

                // ⑦ 未被使用的自定义类型可删除
                string code2 = acts.SaveActivityType(new ActivityTypeDict { TypeName = "临时类型" });
                Assert.False(string.IsNullOrEmpty(code2));
                acts.DeleteActivityType(code2);
                Assert.Null(acts.GetActivityTypeByCode(code2));
            }
        }

        // ================================================================ C 组：经费两类账 / 校验 / 余额 / 历年公式

        [Fact]
        public void T31_收支分类一致性硬校验()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                FundCategory jgIn = fs.GetDefaultCategories(FundTypes.JG, FundDirections.In)[0];
                FundCategory jgOut = fs.GetDefaultCategories(FundTypes.JG, FundDirections.Out)[0];
                var errors = new List<string>();

                // 错配账别：党费账选了党建分类
                var t1 = new FundTransaction
                {
                    FundType = FundTypes.DF, Direction = FundDirections.In, CategoryId = jgIn.Id,
                    Amount = 10m, BizDate = new DateTime(2026, 1, 5), Summary = "错配账别"
                };
                Assert.False(fs.Validate(t1, out errors), "账别错配应失败");
                Assert.Contains(errors, e => e.Contains("不属于当前账别"));
                Assert.Throws<BusinessException>(() => { fs.Save(t1); });

                // 错配方向：收入选了支出分类
                var t2 = new FundTransaction
                {
                    FundType = FundTypes.JG, Direction = FundDirections.In, CategoryId = jgOut.Id,
                    Amount = 10m, BizDate = new DateTime(2026, 1, 5), Summary = "错配方向"
                };
                Assert.False(fs.Validate(t2, out errors), "方向错配应失败");
                Assert.Contains(errors, e => e.Contains("方向"));
                Assert.Throws<BusinessException>(() => { fs.Save(t2); });

                // 摘要为空
                FundTransaction t3 = Tx(fs, FundTypes.JG, FundDirections.In, 10m, new DateTime(2026, 1, 5), "   ");
                Assert.False(fs.Validate(t3, out errors), "摘要为空应失败");
                Assert.Contains(errors, e => e.Contains("摘要"));
                Assert.Throws<BusinessException>(() => { fs.Save(t3); });

                // 关联不存在的活动
                FundTransaction t4 = Tx(fs, FundTypes.JG, FundDirections.In, 10m, new DateTime(2026, 1, 5), "关联不存在活动");
                t4.ActivityId = 999999;
                Assert.False(fs.Validate(t4, out errors), "关联不存在的活动应失败");
                Assert.Contains(errors, e => e.Contains("关联的活动不存在"));
                Assert.Throws<BusinessException>(() => { fs.Save(t4); });

                Assert.Equal(0, fs.GetTransactions().Count);
                Assert.Equal(0m, fs.GetCurrentBalance());
            }
        }

        [Fact]
        public void T32_收支金额格式校验_0负数三位小数拒绝()
        {
            decimal amount;
            string error;

            Assert.False(MoneyHelper.TryParseFundAmount("0", out amount, out error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.False(MoneyHelper.TryParseFundAmount("-1", out amount, out error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.False(MoneyHelper.TryParseFundAmount("12.345", out amount, out error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Contains("两位小数", error);
            Assert.True(MoneyHelper.TryParseFundAmount("12.34", out amount, out error), error);
            Assert.Equal(12.34m, amount);

            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                Assert.False(fs.ValidateAmountText("0", out amount, out error));
                Assert.False(string.IsNullOrEmpty(error));
                Assert.False(fs.ValidateAmountText("-1", out amount, out error));
                Assert.False(string.IsNullOrEmpty(error));
                Assert.False(fs.ValidateAmountText("12.345", out amount, out error));
                Assert.False(string.IsNullOrEmpty(error));
                Assert.True(fs.ValidateAmountText("12.34", out amount, out error), error);
                Assert.Equal(12.34m, amount);
            }
        }

        [Fact]
        public void T33_分类停用与删除保护()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);

                // ① 保存自定义分类
                long cid = fs.SaveCategory(new FundCategory { Name = "专项活动经费", FundType = FundTypes.JG, Direction = FundDirections.Out, SortOrder = 99, Remark = "自定义" });
                Assert.True(cid > 0);
                FundCategory cat = fs.GetCategory(cid);
                Assert.NotNull(cat);
                Assert.Equal(cid, cat.Id);
                Assert.Equal("专项活动经费", cat.Name);
                Assert.Equal(FundTypes.JG, cat.FundType);
                Assert.Equal(FundDirections.Out, cat.Direction);
                Assert.True(cat.IsActive);
                Assert.False(cat.IsBuiltin);
                Assert.Equal(0, cat.UsedCount);

                // ② 用该分类记一笔（或按分类名直接传入）
                FundTransaction t1 = Tx(fs, FundTypes.JG, FundDirections.Out, 66.60m, new DateTime(2026, 2, 2), "使用自定义分类的既有记录");
                t1.CategoryId = cid;
                t1.CategoryNameSnapshot = "专项活动经费";
                long id1 = fs.Save(t1);
                Assert.Equal(1, fs.GetCategory(cid).UsedCount);
                FundTransaction saved1 = fs.GetTransaction(id1);
                Assert.Equal(cid, saved1.CategoryId);
                Assert.Equal("专项活动经费", saved1.CategoryNameSnapshot);
                Assert.Equal("专项活动经费", saved1.CategoryName);

                // ③ 停用分类：默认分类不再返回，管理列表仍返回并带引用笔数
                fs.SetCategoryActive(cid, false);
                Assert.False(fs.GetCategory(cid).IsActive);
                Assert.DoesNotContain(fs.GetDefaultCategories(FundTypes.JG, FundDirections.Out), c => c.Id == cid);
                List<FundCategory> managed = fs.GetCategories(FundTypes.JG, FundDirections.Out);
                Assert.Contains(managed, c => c.Id == cid && c.UsedCount == 1);

                // ④ 新记录使用停用分类被硬校验阻断
                FundTransaction tNew = Tx(fs, FundTypes.JG, FundDirections.Out, 10m, new DateTime(2026, 2, 4), "新记录用停用分类");
                tNew.CategoryId = cid;
                tNew.CategoryNameSnapshot = null;
                List<string> errors;
                Assert.False(fs.Validate(tNew, out errors), "新记录用停用分类应失败");
                Assert.Contains(errors, e => e.Contains("停用"));
                Assert.Throws<BusinessException>(() => { fs.Save(tNew); });
                Assert.Equal(1, fs.GetTransactions().Count);

                // ⑤ 编辑原记录保留原分类可保存
                FundTransaction editRow = fs.GetTransaction(id1);
                editRow.Summary = "既有记录补充说明";
                List<string> errs2;
                Assert.True(fs.Validate(editRow, out errs2), string.Join(";", errs2.ToArray()));
                fs.Save(editRow);
                FundTransaction re = fs.GetTransaction(id1);
                Assert.Equal("既有记录补充说明", re.Summary);
                Assert.Equal(cid, re.CategoryId);
                Assert.Equal(66.60m, re.Amount);

                // ⑥ 改绑到停用分类被阻断
                FundCategory otherCat = fs.GetDefaultCategories(FundTypes.JG, FundDirections.Out).First(c => c.Id != cid);
                FundTransaction t2 = Tx(fs, FundTypes.JG, FundDirections.Out, 5m, new DateTime(2026, 2, 3), "另一笔正常记录");
                t2.CategoryId = otherCat.Id;
                t2.CategoryNameSnapshot = otherCat.Name;
                long id2 = fs.Save(t2);
                FundTransaction x = fs.GetTransaction(id2);
                x.CategoryId = cid;
                x.CategoryNameSnapshot = null;
                List<string> errors3;
                Assert.False(fs.Validate(x, out errors3), "改绑到停用分类应失败");
                Assert.Contains(errors3, e3 => e3.Contains("停用"));
                Assert.Throws<BusinessException>(() => { fs.Save(x); });
                Assert.Equal(otherCat.Id, fs.GetTransaction(id2).CategoryId);

                // ⑦ 有引用笔数的分类调 DeleteIfUnused 抛异常
                BusinessException exUsed = Assert.Throws<BusinessException>(() => { new FundCategoryRepo(env.Db).DeleteIfUnused(cid); });
                Assert.Contains("引用", exUsed.Message);
                Assert.Contains("停用", exUsed.Message);
                Assert.Throws<BusinessException>(() => { fs.DeleteCategory(cid); });

                // ⑧ 未使用的自定义分类可删除
                long cid3 = fs.SaveCategory(new FundCategory { Name = "未使用的临时分类", FundType = FundTypes.JG, Direction = FundDirections.In });
                Assert.True(cid3 > 0);
                fs.DeleteCategory(cid3);
                Assert.Null(fs.GetCategory(cid3));
            }
        }

        [Fact]
        public void T34_两账期初与当前结余独立()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                var settings = new SettingsService(env.Db);
                SetOpenings(settings, 1000m, 50m);
                Assert.Equal(1000m, fs.GetOpening(FundTypes.JG));
                Assert.Equal(50m, fs.GetOpening(FundTypes.DF));
                Assert.Equal(1050m, fs.GetOpening(null));

                fs.Save(Tx(fs, FundTypes.JG, FundDirections.In, 500m, new DateTime(2026, 2, 3), "党建经费拨款"));
                fs.Save(Tx(fs, FundTypes.JG, FundDirections.Out, 200m, new DateTime(2026, 2, 10), "学习资料印刷"));
                fs.Save(Tx(fs, FundTypes.DF, FundDirections.In, 100m, new DateTime(2026, 2, 12), "党员党费收入"));

                Assert.Equal(1300m, fs.GetCurrentBalance(FundTypes.JG));
                Assert.Equal(150m, fs.GetCurrentBalance(FundTypes.DF));
                Assert.Equal(1450m, fs.GetCurrentBalance());
                Assert.Equal(1450m, fs.GetCurrentBalance("全部"));

                FundAccountSummary sj = fs.GetAccountSummary(FundTypes.JG);
                Assert.Equal(FundTypes.JG, sj.FundType);
                Assert.Equal(1000m, sj.Opening);
                Assert.Equal(500m, sj.TotalIncome);
                Assert.Equal(200m, sj.TotalExpense);
                Assert.Equal(1300m, sj.Balance);
                Assert.Equal("1300.00", sj.BalanceText);
                Assert.Equal(2, sj.Count);

                FundAccountSummary sd = fs.GetAccountSummary(FundTypes.DF);
                Assert.Equal(50m, sd.Opening);
                Assert.Equal(100m, sd.TotalIncome);
                Assert.Equal(0m, sd.TotalExpense);
                Assert.Equal(150m, sd.Balance);
                Assert.Equal(1, sd.Count);

                FundAccountSummary sa = fs.GetAccountSummary();
                Assert.Equal(1050m, sa.Opening);
                Assert.Equal(600m, sa.TotalIncome);
                Assert.Equal(200m, sa.TotalExpense);
                Assert.Equal(1450m, sa.Balance);
                Assert.Equal(3, sa.Count);

                Assert.Equal(1050m, fs.GetOpening("全部"));
            }
        }

        [Fact]
        public void T35_超结余警告不阻断_确认后负结余精确()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                var settings = new SettingsService(env.Db);
                SetOpenings(settings, 100m, 0m);

                FundTransaction expense = Tx(fs, FundTypes.JG, FundDirections.Out, 150m, new DateTime(2026, 3, 3), "超支测试");
                OverdraftCheck chk = fs.CheckOverdraft(expense);
                Assert.True(chk.NeedsWarning);
                Assert.Equal(100m, chk.CurrentBalance);
                Assert.Equal(-50m, chk.ProjectedBalance);
                Assert.Contains("-50.00", chk.Message);
                Assert.Contains("账面结余", chk.Message);

                List<string> errs;
                Assert.True(fs.Validate(expense, out errs), string.Join(";", errs.ToArray()));

                // 不确认（false）则阻断
                BusinessException ex = Assert.Throws<BusinessException>(() => { fs.Save(expense, false); });
                Assert.Contains("-50.00", ex.Message);
                Assert.Equal(0, fs.GetTransactions().Count);
                Assert.Equal(100m, fs.GetCurrentBalance(FundTypes.JG));

                // 收入永不警告
                FundTransaction income = Tx(fs, FundTypes.JG, FundDirections.In, 10m, new DateTime(2026, 3, 3), "收入不警告");
                OverdraftCheck chkIncome = fs.CheckOverdraft(income);
                Assert.False(chkIncome.NeedsWarning);
                Assert.Equal(100m, chkIncome.ProjectedBalance);

                // 确认（true）后允许保存为负
                long id = fs.Save(expense, true);
                Assert.True(id > 0);
                Assert.Equal(-50m, fs.GetCurrentBalance(FundTypes.JG));
                FundTransaction saved = fs.GetTransaction(id);
                Assert.Equal(150m, saved.Amount);
                Assert.Equal(FundDirections.Out, saved.Direction);
                Assert.Equal(FundTypes.JG, saved.FundType);

                FundAccountSummary sj = fs.GetAccountSummary(FundTypes.JG);
                Assert.Equal(-50m, sj.Balance);
                Assert.Equal("-50.00", sj.BalanceText);
                Assert.Equal(0m, sj.TotalIncome);
                Assert.Equal(150m, sj.TotalExpense);
                Assert.Equal(0m, fs.GetAccountSummary(FundTypes.DF).Balance);

                FundTransaction second = Tx(fs, FundTypes.JG, FundDirections.Out, 1m, new DateTime(2026, 3, 4), "再支出");
                OverdraftCheck chk2 = fs.CheckOverdraft(second);
                Assert.True(chk2.NeedsWarning);
                Assert.Equal(-50m, chk2.CurrentBalance);
                Assert.Equal(-51m, chk2.ProjectedBalance);

                // 编辑减额：排除本条原金额后模拟
                FundTransaction edit = fs.GetTransaction(id);
                edit.Amount = 20m;
                OverdraftCheck chkEdit = fs.CheckOverdraft(edit);
                Assert.Equal(100m, chkEdit.CurrentBalance);
                Assert.Equal(80m, chkEdit.ProjectedBalance);
                Assert.False(chkEdit.NeedsWarning);
            }
        }

        [Fact]
        public void T36_选定年五指标精确_边界日期与独立累加()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                var settings = new SettingsService(env.Db);
                List<FundTransaction> saved = SeedFlows(fs, settings, ThreeYearFlows());
                Assert.Equal(10, saved.Count);

                // 硬编码口径（期初：党建 1000，党费 50）
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.JG, 2024), 1000m, 500m, 200m, 300m, 1300m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.JG, 2025), 1300m, 150m, 300m, -150m, 1150m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.JG, 2026), 1150m, 400m, 90m, 310m, 1460m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.DF, 2024), 50m, 0m, 0m, 0m, 50m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.DF, 2025), 50m, 20m, 0m, 20m, 70m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.DF, 2026), 70m, 0m, 10m, -10m, 60m);
                AssertIndicators(fs.BuildBalanceIndicators(FundTypes.JG, 2023), 1000m, 0m, 0m, 0m, 1000m);

                // 独立复算（不调用被测静态方法，自己按明细加总）
                foreach (int y in new[] { 2024, 2025, 2026 })
                {
                    foreach (string ft in FundTypes.All)
                    {
                        decimal opening = ft == FundTypes.JG ? 1000m : 50m;
                        List<FundTransaction> mine = saved.Where(t => t.FundType == ft).ToList();
                        DateTime yStart = new DateTime(y, 1, 1);
                        DateTime yEnd = new DateTime(y, 12, 31);
                        decimal carry = opening + mine.Where(t => t.BizDate < yStart).Sum(t => t.SignedAmount);
                        decimal yin = mine.Where(t => t.BizDate >= yStart && t.BizDate <= yEnd && t.Direction == FundDirections.In).Sum(t => t.Amount);
                        decimal yout = mine.Where(t => t.BizDate >= yStart && t.BizDate <= yEnd && t.Direction == FundDirections.Out).Sum(t => t.Amount);
                        decimal end = opening + mine.Where(t => t.BizDate <= yEnd).Sum(t => t.SignedAmount);
                        AssertIndicators(fs.BuildBalanceIndicators(ft, y), carry, yin, yout, yin - yout, end);
                    }
                }
            }
        }

        [Fact]
        public void T37_三列合并一致性()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                var settings = new SettingsService(env.Db);
                SeedFlows(fs, settings, ThreeYearFlows());

                foreach (int y in new[] { 2022, 2023, 2024, 2025, 2026, 2027 })
                {
                    FundBalanceIndicators all = fs.BuildBalanceIndicators(null, y);
                    FundBalanceIndicators jg = fs.BuildBalanceIndicators(FundTypes.JG, y);
                    FundBalanceIndicators df = fs.BuildBalanceIndicators(FundTypes.DF, y);
                    AssertIndicators(all, jg.CarryIn + df.CarryIn, jg.YearIncome + df.YearIncome,
                        jg.YearExpense + df.YearExpense, jg.YearNet + df.YearNet, jg.YearEndTotal + df.YearEndTotal);

                    FundBalanceIndicators alias1 = fs.BuildBalanceIndicators("全部", y);
                    AssertIndicators(alias1, all.CarryIn, all.YearIncome, all.YearExpense, all.YearNet, all.YearEndTotal);
                    FundBalanceIndicators alias2 = fs.BuildBalanceIndicators("ALL", y);
                    AssertIndicators(alias2, all.CarryIn, all.YearIncome, all.YearExpense, all.YearNet, all.YearEndTotal);
                }
            }
        }

        [Fact]
        public void T38_逐年结余一览衔接()
        {
            using (var env = new TestEnv())
            {
                var fs = new FundService(env.Db);
                var settings = new SettingsService(env.Db);
                SeedFlows(fs, settings, ThreeYearFlows());

                int thisYear = DateTime.Today.Year;
                foreach (string scope in new[] { null, "全部", "ALL", FundTypes.JG, FundTypes.DF })
                {
                    // 年份集合 = 该口径下流水出现的年份 ∪ {今年}（党费账无 2024 年流水，故其年份为 2025、2026）
                    SortedSet<int> expectedSet = new SortedSet<int>(new[] { thisYear });
                    if (scope == FundTypes.DF)
                    {
                        expectedSet.Add(2025);
                        expectedSet.Add(2026);
                    }
                    else
                    {
                        expectedSet.Add(2024);
                        expectedSet.Add(2025);
                        expectedSet.Add(2026);
                    }
                    int[] expectedYears = expectedSet.ToArray();
                    List<YearlyBalanceRow> rows = fs.BuildYearlyRows(scope);
                    Assert.Equal(expectedYears, rows.Select(r => r.Year).ToArray());
                    Assert.Equal(expectedYears.Length, rows.Count);
                    for (int i = 0; i < rows.Count; i++)
                    {
                        YearlyBalanceRow row = rows[i];
                        FundBalanceIndicators ind = fs.BuildBalanceIndicators(scope, row.Year);
                        AssertIndicators(ind, row.CarryIn, row.YearIncome, row.YearExpense, row.YearNet, row.YearEndTotal);
                        if (i > 0)
                        {
                            Assert.Equal(rows[i - 1].YearEndTotal, row.CarryIn);
                            Assert.Equal(rows[i - 1].YearEndTotal + row.YearNet, row.YearEndTotal);
                        }
                    }
                    YearlyBalanceRow r2026 = rows.Single(r => r.Year == 2026);
                    if (scope == FundTypes.JG) Assert.Equal(1460m, r2026.YearEndTotal);
                    else if (scope == FundTypes.DF) Assert.Equal(60m, r2026.YearEndTotal);
                    else Assert.Equal(1520m, r2026.YearEndTotal);
                }
            }
        }

        [Fact]
        public void T39_按活动查关联收支与标题实时()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var fs = new FundService(env.Db);
                var repo = new FundTransactionRepo(env.Db);
                Member m1 = AddMember(ms, "钱一");

                Activity a = NewActivity(ActivityTypes.PartyLecture, ActivityStatus.Done, "原会议标题", new DateTime(2026, 6, 10, 9, 0, 0));
                a.Attendees = AllPresent(m1);
                long aid = acts.SaveActivity(a);

                FundTransaction e1 = Tx(fs, FundTypes.JG, FundDirections.Out, 120m, new DateTime(2026, 6, 10), "会议资料印刷（一）");
                e1.ActivityId = aid;
                long id1 = fs.Save(e1);
                FundTransaction e2 = Tx(fs, FundTypes.JG, FundDirections.Out, 80.50m, new DateTime(2026, 6, 9), "会议横幅制作（二）");
                e2.ActivityId = aid;
                long id2 = fs.Save(e2);
                FundTransaction e3 = Tx(fs, FundTypes.DF, FundDirections.Out, 30m, new DateTime(2026, 6, 11), "党费列支会议用品（三）");
                e3.ActivityId = aid;
                long id3 = fs.Save(e3);
                FundTransaction in1 = Tx(fs, FundTypes.JG, FundDirections.In, 10m, new DateTime(2026, 6, 8), "活动赞助收入");
                in1.ActivityId = aid;
                long id4 = fs.Save(in1);
                FundTransaction other = Tx(fs, FundTypes.JG, FundDirections.Out, 999m, new DateTime(2026, 6, 12), "不关联本会议的支出");
                long id5 = fs.Save(other);

                List<FundTransaction> linked = repo.GetByActivity(aid);
                Assert.Equal(4, linked.Count);
                long[] expectedOrder = { id4, id2, id1, id3 };
                Assert.Equal(expectedOrder, linked.Select(t => t.Id).ToArray());
                Assert.False(linked.Any(t => t.Id == id5));
                Assert.All(linked, t => Assert.Equal(aid, t.ActivityId));
                Assert.All(linked, t => Assert.Equal("原会议标题", t.ActivityTitle));
                Assert.All(linked, t => Assert.False(string.IsNullOrEmpty(t.CategoryName)));
                Assert.Equal(230.50m, linked.Where(t => t.Direction == FundDirections.Out).Sum(t => t.Amount));

                ActivityFundSummary summary = fs.GetActivityFundSummary(aid);
                Assert.Equal(aid, summary.ActivityId);
                Assert.Equal(4, summary.Count);
                Assert.Equal(3, summary.ExpenseCount);
                Assert.Equal(230.50m, summary.ExpenseTotal);
                Assert.Equal(1, summary.IncomeCount);
                Assert.Equal(10m, summary.IncomeTotal);
                Assert.Equal(4, summary.Transactions.Count);
                Assert.Equal(expectedOrder, summary.Transactions.Select(t => t.Id).ToArray());
                Assert.Equal(4, fs.GetTransactionsForActivity(aid).Count);

                // 活动改名后关联流水查询的标题实时反映新标题
                Activity loaded = acts.GetActivity(aid);
                loaded.Title = "新会议标题（已修订）";
                acts.SaveActivity(loaded);
                Assert.Equal("新会议标题（已修订）", acts.GetActivity(aid).Title);
                foreach (FundTransaction t in repo.GetByActivity(aid))
                    Assert.Equal("新会议标题（已修订）", t.ActivityTitle);
                Assert.Equal("新会议标题（已修订）", fs.GetTransaction(id1).ActivityTitle);
                Assert.Null(fs.GetTransaction(id5).ActivityId);
                ActivityFundSummary summary2 = fs.GetActivityFundSummary(aid);
                Assert.Equal(230.50m, summary2.ExpenseTotal);
                Assert.Equal(10m, summary2.IncomeTotal);
            }
        }

        [Fact]
        public void T40_党员详情党费数据实时一致_无旧缓存()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member zhang = AddMember(ms, "张三");
                Member li = AddMember(ms, "李四");
                int year = DateTime.Today.Year;
                string ym = year.ToString("D4", CultureInfo.InvariantCulture) + "-03";
                string msg;

                // 第一轮：张三 100 已缴，李四 50 已缴
                bool ok1 = ds.SaveMonthBatch(ym, new List<DuesEditRow>
                {
                    new DuesEditRow { MemberId = zhang.Id, MemberName = "张三", AmountText = "100", IsPaid = true },
                    new DuesEditRow { MemberId = li.Id, MemberName = "李四", AmountText = "50", IsPaid = true }
                }, out msg);
                Assert.True(ok1, msg);

                MemberDuesYearSummary s1 = ds.GetMemberYearSummary(zhang.Id, year);
                DuesMonthCellView mar1 = s1.Rows.Single(r => r.YearMonth == ym);
                Assert.True(mar1.IsPaid);
                Assert.False(mar1.IsSlash);
                Assert.Equal(100m, mar1.PaidAmount);
                Assert.Equal("100", mar1.AmountDisplay);
                Assert.Equal("已缴", mar1.StatusText);
                Assert.Equal(1, s1.PaidMonths);
                Assert.Equal(0, s1.SlashMonths);
                Assert.Equal(100m, s1.PaidAmountSum);

                DuesRecord rec1 = ds.GetOne(zhang.Id, ym);
                Assert.NotNull(rec1);
                Assert.True(rec1.IsPaid);
                Assert.False(rec1.IsSlash);
                Assert.Equal(100m, rec1.Amount);

                DuesMonthSummary m1 = ds.GetMonthSummary(ym);
                Assert.Equal(2, m1.PaidCount);
                Assert.Equal(150m, m1.PaidAmountSum);
                Assert.Equal(0, m1.SlashCount);
                Assert.Equal(0, m1.UnpaidCount);
                Assert.Equal("已缴", ms.LoadCurrentMonthDuesStatusText(zhang, ym));

                // 第二轮：同月改为 张三 "/"（免缴），李四 60 已缴
                bool ok2 = ds.SaveMonthBatch(ym, new List<DuesEditRow>
                {
                    new DuesEditRow { MemberId = zhang.Id, MemberName = "张三", AmountText = "/", IsPaid = false },
                    new DuesEditRow { MemberId = li.Id, MemberName = "李四", AmountText = "60", IsPaid = true }
                }, out msg);
                Assert.True(ok2, msg);

                MemberDuesYearSummary s2 = ds.GetMemberYearSummary(zhang.Id, year);
                DuesMonthCellView mar2 = s2.Rows.Single(r => r.YearMonth == ym);
                Assert.True(mar2.IsSlash);
                Assert.False(mar2.IsPaid);
                Assert.Equal("/", mar2.AmountDisplay);
                Assert.Equal("/", mar2.StatusText);
                Assert.Equal(0m, mar2.PaidAmount);
                Assert.Equal(0, s2.PaidMonths);
                Assert.Equal(1, s2.SlashMonths);
                Assert.Equal(0m, s2.PaidAmountSum);

                DuesRecord rec2 = ds.GetOne(zhang.Id, ym);
                Assert.NotNull(rec2);
                Assert.True(rec2.IsSlash);
                Assert.False(rec2.IsPaid);
                Assert.Null(rec2.Amount);

                DuesMonthSummary m2 = ds.GetMonthSummary(ym);
                Assert.Equal(1, m2.PaidCount);
                Assert.Equal(1, m2.SlashCount);
                Assert.Equal(0, m2.UnpaidCount);
                Assert.Equal(60m, m2.PaidAmountSum);
                Assert.Equal(1, m2.BaseCount);
                Assert.Equal("/", ms.LoadCurrentMonthDuesStatusText(zhang, ym));

                MemberDuesYearSummary s3 = ds.GetMemberYearSummary(li.Id, year);
                DuesMonthCellView mar3 = s3.Rows.Single(r => r.YearMonth == ym);
                Assert.Equal(60m, mar3.PaidAmount);
                Assert.Equal("60", mar3.AmountDisplay);
                Assert.True(mar3.IsPaid);
                Assert.Equal("已缴", ms.LoadCurrentMonthDuesStatusText(li, ym));

                // 第三轮：张三 88.5 已缴，李四 "/"
                bool ok3 = ds.SaveMonthBatch(ym, new List<DuesEditRow>
                {
                    new DuesEditRow { MemberId = zhang.Id, MemberName = "张三", AmountText = "88.5", IsPaid = true },
                    new DuesEditRow { MemberId = li.Id, MemberName = "李四", AmountText = "/", IsPaid = false }
                }, out msg);
                Assert.True(ok3, msg);

                MemberDuesYearSummary s4 = ds.GetMemberYearSummary(zhang.Id, year);
                DuesMonthCellView mar4 = s4.Rows.Single(r => r.YearMonth == ym);
                Assert.Equal(88.5m, mar4.PaidAmount);
                Assert.Equal("88.5", mar4.AmountDisplay);
                Assert.False(mar4.IsSlash);
                DuesMonthSummary m3 = ds.GetMonthSummary(ym);
                Assert.Equal(1, m3.PaidCount);
                Assert.Equal(1, m3.SlashCount);
                Assert.Equal(88.5m, m3.PaidAmountSum);
                DuesRecord recLi = ds.GetOne(li.Id, ym);
                Assert.NotNull(recLi);
                Assert.True(recLi.IsSlash);
                Assert.Null(recLi.Amount);
            }
        }
    }
}
