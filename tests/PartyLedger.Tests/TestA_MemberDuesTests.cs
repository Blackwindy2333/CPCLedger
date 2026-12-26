using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using PartyLedger.Core;
using PartyLedger.Models;
using PartyLedger.Services;
using Xunit;

namespace PartyLedger.Tests
{
    /// <summary>
    /// A 组（计划 §14.2 第 1–20 条）：党员档案 + 党费基础规则。
    /// 覆盖：必填校验、身份证唯一/长度预警、在册标志、级联删除、党费金额精度与“/”空缺、
    /// 整表保存全部校验通过才落库、幂等 Upsert、三类汇总口径、年度对账、连续未缴/组织生活提醒口径。
    /// </summary>
    public class TestA_MemberDuesTests
    {
        private static int _seq;

        private static string NextIdCard()
        {
            int n = System.Threading.Interlocked.Increment(ref _seq);
            return "33010119900101" + n.ToString("D4", CultureInfo.InvariantCulture);
        }

        private static Member NewMember(string name, string idCard = null)
        {
            return new Member { Name = name, IdCard = idCard ?? NextIdCard() };
        }

        private static Member AddMember(MemberService ms, string name, string idCard = null,
            DateTime? joinDate = null, DateTime? joinBranchDate = null, DateTime? leaveBranchDate = null)
        {
            var m = new Member
            {
                Name = name,
                IdCard = idCard ?? NextIdCard(),
                JoinDate = joinDate,
                JoinBranchDate = joinBranchDate,
                LeaveBranchDate = leaveBranchDate
            };
            long id = ms.Save(m);
            Assert.True(id > 0);
            return ms.GetById(id);
        }

        private static DuesEditRow Row(Member m, string amountText, bool isPaid)
        {
            return new DuesEditRow { MemberId = m.Id, MemberName = m.Name, AmountText = amountText, IsPaid = isPaid };
        }

        private static void SaveOne(DuesService ds, string ym, Member m, string amountText, bool isPaid)
        {
            string msg;
            bool ok = ds.SaveMonthBatch(ym, new List<DuesEditRow> { Row(m, amountText, isPaid) }, out msg);
            Assert.True(ok, "保存党费失败（" + ym + "）：" + msg);
        }

        private static ActivityAttendee NewAttendee(Member m, bool present)
        {
            return new ActivityAttendee
            {
                MemberId = m.Id,
                MemberName = m.Name,
                ShouldAttend = true,
                IsPresent = present,
                AbsenceReason = present ? "" : "请假"
            };
        }

        private static Activity NewDoneActivity(string title, DateTime start, ActivityAttendee[] attendees)
        {
            return NewDoneActivity(title, start, attendees, true, ActivityTypes.PartyLecture);
        }

        private static Activity NewDoneActivity(string title, DateTime start, ActivityAttendee[] attendees,
            bool countAsOrgLife, string typeCode)
        {
            return new Activity
            {
                TypeCode = typeCode,
                Title = title,
                Status = ActivityStatus.Done,
                StartTime = start,
                EndTime = start.AddHours(1),
                Location = "党员活动室",
                HostName = "支部书记",
                RecorderName = "组织委员",
                TeacherName = "支部书记",
                Content = "本次活动已按计划开展，记录完整。",
                CountAsOrgLife = countAsOrgLife,
                Attendees = new List<ActivityAttendee>(attendees ?? new ActivityAttendee[0]),
                Reviews = new List<DemocraticReview>()
            };
        }

        private static Activity NewPlanActivity(string title, DateTime start, ActivityAttendee[] attendees)
        {
            return new Activity
            {
                TypeCode = ActivityTypes.ThemePartyDay,
                Title = title,
                Status = ActivityStatus.Plan,
                StartTime = start,
                EndTime = start.AddHours(1),
                Location = "党员活动室",
                HostName = "支部书记",
                RecorderName = "组织委员",
                Content = "",
                CountAsOrgLife = true,
                Attendees = new List<ActivityAttendee>(attendees ?? new ActivityAttendee[0]),
                Reviews = new List<DemocraticReview>()
            };
        }

        // ==================================================================
        // T01 必填校验：姓名、身份证号为空阻断；选填字段留空允许保存
        // ==================================================================
        [Fact]
        public void T01_Member_RequiredFields_Block_And_OptionalBlankAllowed()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);

                var bad = new Member { Name = "   ", IdCard = "  " };
                List<string> errors, warnings;
                ms.Validate(bad, out errors, out warnings);
                Assert.Equal(2, errors.Count);
                Assert.Contains("姓名不能为空。", errors);
                Assert.Contains("身份证号不能为空。", errors);

                BusinessException ex = Assert.Throws<BusinessException>(() => ms.Save(bad));
                Assert.Contains("姓名不能为空。", ex.Message);
                Assert.Contains("身份证号不能为空。", ex.Message);
                Assert.Empty(ms.GetAll(null, "All"));

                // 选填字段全部留空（null）也允许保存
                var good = new Member
                {
                    Name = "  张三  ",
                    IdCard = " 330101 19900101 0011 ",
                    Phone = null,
                    WorkUnit = null,
                    AdminDuty = null,
                    WorkUnitAddress = null,
                    Remark = null
                };
                ms.Validate(good, out errors, out warnings);
                Assert.True(errors.Count == 0, string.Join(" | ", errors.ToArray()));
                Assert.Empty(warnings);
                Assert.True(ms.Save(good) > 0);

                Member saved = ms.GetById(good.Id);
                Assert.NotNull(saved);
                Assert.Equal("张三", saved.Name);
                Assert.Equal("330101199001010011", saved.IdCard);
                Assert.Equal("", saved.Phone);
                Assert.Equal("", saved.WorkUnit);
                Assert.Equal("", saved.AdminDuty);
                Assert.Equal("", saved.WorkUnitAddress);
                Assert.Equal("", saved.Remark);
                Assert.Null(saved.JoinDate);
                Assert.Null(saved.JoinBranchDate);
                Assert.Null(saved.LeaveBranchDate);
                Assert.True(saved.IsOnRoster);
            }
        }

        // ==================================================================
        // T02 身份证号全库唯一（大小写 x、首尾空格归一后），错误信息包含既有党员姓名
        // ==================================================================
        [Fact]
        public void T02_Member_IdCard_Unique_Normalized()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                Member a = AddMember(ms, "王五", "33010119900101001x");
                Assert.Equal("33010119900101001X", a.IdCard);
                Assert.Equal("王五", ms.FindNameByIdCard(" 330101 19900101 001X "));

                var dup = new Member { Name = "重复人", IdCard = " 330101 19900101 001X " };
                List<string> errors, warnings;
                ms.Validate(dup, out errors, out warnings);
                Assert.NotEmpty(errors);
                Assert.Contains(errors, e => e.Contains("该身份证号已存在于党员档案中（王五）"));
                Assert.Contains(errors, e => e.Contains("请勿重复建档"));

                BusinessException ex = Assert.Throws<BusinessException>(() => ms.Save(dup));
                Assert.Contains("王五", ex.Message);
                Assert.Single(ms.GetAll(null, "All"));

                // 小写 x 的另一种写法同样被识别为重复
                var dup2 = new Member { Name = "重复人2", IdCard = "33010119900101001x" };
                Assert.Throws<BusinessException>(() => ms.Save(dup2));
                Assert.Single(ms.GetAll(null, "All"));

                // 本人修改其它字段（身份证号不变）不视为重复
                a.Name = "王五改";
                ms.Save(a);
                Assert.Equal("王五改", ms.GetById(a.Id).Name);
                Assert.Single(ms.GetAll(null, "All"));
            }
        }

        // ==================================================================
        // T03 身份证号长度不在 15–20 只给 warnings，仍允许保存
        // ==================================================================
        [Fact]
        public void T03_Member_IdCardLength_WarningOnly_SaveAllowed()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                List<string> errors, warnings;

                var shortM = new Member { Name = "短号", IdCard = "12345" };
                ms.Validate(shortM, out errors, out warnings);
                Assert.Empty(errors);
                Assert.Contains(warnings, w => w.Contains("身份证号长度异常（5 位）"));
                Assert.True(ms.Save(shortM) > 0);
                Assert.NotNull(ms.GetById(shortM.Id));

                var longM = new Member { Name = "长号", IdCard = new string('9', 21) };
                ms.Validate(longM, out errors, out warnings);
                Assert.Empty(errors);
                Assert.Contains(warnings, w => w.Contains("身份证号长度异常（21 位）"));
                Assert.True(ms.Save(longM) > 0);
                Assert.NotNull(ms.GetById(longM.Id));

                // 边界值 15 / 20 位不产生长度提示
                foreach (int len in new[] { 15, 20 })
                {
                    var m = new Member { Name = "边界" + len.ToString(CultureInfo.InvariantCulture), IdCard = new string('7', len) };
                    ms.Validate(m, out errors, out warnings);
                    Assert.Empty(errors);
                    Assert.DoesNotContain(warnings, w => w.Contains("身份证号长度异常"));
                }
                // 14 / 21 位只提示、不阻断
                foreach (int len in new[] { 14, 21 })
                {
                    var m = new Member { Name = "越界" + len.ToString(CultureInfo.InvariantCulture), IdCard = new string(len == 14 ? '8' : '6', len) };
                    ms.Validate(m, out errors, out warnings);
                    Assert.Empty(errors);
                    Assert.Contains(warnings, w => w.Contains("身份证号长度异常（" + len.ToString(CultureInfo.InvariantCulture) + " 位）"));
                }
            }
        }

        // ==================================================================
        // T04 在册标志 IsOnRoster：转出后为 false，清空转出日期保存后恢复 true
        // ==================================================================
        [Fact]
        public void T04_Member_IsOnRoster_Roundtrip()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                Member m = AddMember(ms, "在册测试", null, new DateTime(2025, 1, 1), new DateTime(2025, 1, 1), null);
                Assert.True(m.IsOnRoster);
                Assert.Contains(ms.GetRoster(), x => x.Id == m.Id);

                // 转出
                m.LeaveBranchDate = new DateTime(2026, 6, 30);
                ms.Save(m);
                Member afterLeave = ms.GetById(m.Id);
                Assert.False(afterLeave.IsOnRoster);
                Assert.DoesNotContain(ms.GetRoster(), x => x.Id == m.Id);
                Assert.Contains(ms.GetRoster(null, true), x => x.Id == m.Id);

                // 清空转出日期 → 恢复在册
                afterLeave.LeaveBranchDate = null;
                ms.Save(afterLeave);
                Member afterClear = ms.GetById(m.Id);
                Assert.Null(afterClear.LeaveBranchDate);
                Assert.True(afterClear.IsOnRoster);
                Assert.Contains(ms.GetRoster(), x => x.Id == m.Id);
            }
        }

        // ==================================================================
        // T05 删除党员：级联清理党费/出席/评议/豁免；活动主记录与经费流水保留
        // ==================================================================
        [Fact]
        public void T05_Member_Delete_CascadesFourTables_KeepsActivityAndFunds()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                var acts = new ActivityService(env.Db);
                var att = new AttendanceAnalysisService(env.Db);
                var fs = new FundService(env.Db);

                Member t = AddMember(ms, "被删党员");
                Member o = AddMember(ms, "保留党员");

                string msg;
                bool saved = ds.SaveMonthBatch("2026-01",
                    new List<DuesEditRow> { Row(t, "50", true), Row(o, "20", true) }, out msg);
                Assert.True(saved, msg);

                long exId = att.InsertExemption(new AttendanceExemption
                {
                    MemberId = t.Id,
                    StartMonth = "2026-02",
                    EndMonth = "2026-06",
                    Reason = "外出学习"
                });
                Assert.True(exId > 0);

                // 活动 1：已开展支部党员大会，t 与 o 均出席
                var a1 = new Activity
                {
                    TypeCode = ActivityTypes.BranchAssembly,
                    Title = "2026年1月支部党员大会",
                    Status = ActivityStatus.Done,
                    StartTime = new DateTime(2026, 1, 10, 9, 0, 0),
                    EndTime = new DateTime(2026, 1, 10, 10, 30, 0),
                    Location = "党员活动室",
                    HostName = "支部书记",
                    RecorderName = "组织委员",
                    Content = "学习上级会议精神，研究年度工作安排。",
                    CountAsOrgLife = true,
                    Attendees = new List<ActivityAttendee> { NewAttendee(t, true), NewAttendee(o, true) },
                    Reviews = new List<DemocraticReview>()
                };
                long a1Id = acts.SaveActivity(a1);
                Assert.True(a1Id > 0);

                // 活动 2：民主评议党员（计划中），含 t 的出席与评议记录
                var a2 = new Activity
                {
                    TypeCode = ActivityTypes.DemocraticReview,
                    Title = "2026年2月民主评议党员",
                    Status = ActivityStatus.Plan,
                    StartTime = new DateTime(2026, 2, 10, 9, 0, 0),
                    EndTime = new DateTime(2026, 2, 10, 10, 0, 0),
                    Location = "党员活动室",
                    HostName = "支部书记",
                    RecorderName = "组织委员",
                    Content = "",
                    CountAsOrgLife = true,
                    Attendees = new List<ActivityAttendee> { NewAttendee(t, true) },
                    Reviews = new List<DemocraticReview>
                    {
                        new DemocraticReview
                        {
                            MemberId = t.Id,
                            MemberName = t.Name,
                            Grade = "优秀",
                            Opinion = "测评结果良好",
                            ExcellentVotes = 10,
                            QualifiedVotes = 2
                        }
                    }
                };
                long a2Id = acts.SaveActivity(a2);
                Assert.True(a2Id > 0);

                // 关联到活动 1 的一笔党建经费收入
                FundCategory cat = fs.GetCategories(FundTypes.JG, FundDirections.In)
                    .FirstOrDefault(c => c.Name == "上级党建经费拨款");
                Assert.NotNull(cat);
                long txId = fs.Save(new FundTransaction
                {
                    FundType = FundTypes.JG,
                    Direction = FundDirections.In,
                    CategoryId = cat.Id,
                    BizDate = new DateTime(2026, 1, 15),
                    Amount = 100m,
                    Summary = "上级党建经费拨款",
                    ActivityId = a1Id
                });
                Assert.True(txId > 0);

                MemberLinkedCounts before = ms.GetLinkedCounts(t.Id);
                Assert.Equal(1, before.Dues);
                Assert.Equal(2, before.Attendees);
                Assert.Equal(1, before.Reviews);
                Assert.Equal(1, before.Exemptions);
                Assert.Equal(5, before.Total);

                MemberLinkedCounts deleted = ms.DeleteMember(t.Id);
                Assert.Equal(1, deleted.Dues);
                Assert.Equal(2, deleted.Attendees);
                Assert.Equal(1, deleted.Reviews);
                Assert.Equal(1, deleted.Exemptions);

                Assert.Null(ms.GetById(t.Id));
                Assert.Equal(0, ms.GetLinkedCounts(t.Id).Total);

                // 党费：t 的记录被清理，o 的保留
                List<DuesRecord> jan = ds.GetMonthRecords("2026-01");
                Assert.Single(jan);
                Assert.Equal(o.Id, jan[0].MemberId);
                Assert.Equal(20m, jan[0].Amount.Value);
                Assert.Null(ds.GetOne(t.Id, "2026-01"));

                // 豁免：t 的区间被清理
                Assert.Empty(att.GetExemptions(t.Id));

                // 活动主记录仍在；t 的出席/评议被清理；o 的出席保留
                Activity a1After = acts.GetActivity(a1Id);
                Assert.NotNull(a1After);
                Assert.Single(a1After.Attendees);
                Assert.Equal(o.Id, a1After.Attendees[0].MemberId.Value);
                Assert.Equal(1, a1After.ExpectedCount);

                Activity a2After = acts.GetActivity(a2Id);
                Assert.NotNull(a2After);
                Assert.Empty(a2After.Attendees);
                Assert.Empty(a2After.Reviews);

                // 经费流水仍在（金额、活动关联不变）
                FundTransaction txAfter = fs.GetTransaction(txId);
                Assert.NotNull(txAfter);
                Assert.Equal(100m, txAfter.Amount);
                Assert.Equal(a1Id, txAfter.ActivityId.Value);
                Assert.Single(fs.GetTransactionsForActivity(a1Id));
                Assert.Equal(100m, fs.GetCurrentBalance(FundTypes.JG));
            }
        }

        // ==================================================================
        // T06 党费金额手工录入不舍入：12.345 存后重读仍为 12.345m，显示 "12.345"
        // ==================================================================
        [Fact]
        public void T06_Dues_AmountPrecision_NoRounding()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");

                string message;
                bool ok = ds.SaveMonthBatch("2026-03", new List<DuesEditRow> { Row(a, "12.345", true) }, out message);
                Assert.True(ok, message);
                Assert.Contains("2026年3月党费登记已保存", message);

                DuesRecord r = ds.GetOne(a.Id, "2026-03");
                Assert.NotNull(r);
                Assert.True(r.IsPaid);
                Assert.False(r.IsSlash);
                Assert.True(r.Amount.HasValue);
                Assert.Equal(12.345m, r.Amount.Value);
                Assert.Equal("12.345", r.AmountDisplay);
                Assert.Equal("12.345", r.AmountDisplay);
                Assert.Equal(DuesState.Paid, r.State);

                // 重新读取（模拟刷新/重开窗口）仍是原始精度
                DuesRecord again = ds.GetMemberRecords(a.Id).First(x => x.YearMonth == "2026-03");
                Assert.Equal(12.345m, again.Amount.Value);
                Assert.Equal("12.345", again.AmountDisplay);

                // 汇总链路同样不做二次舍入
                Assert.Equal(12.345m, ds.GetYearPaidAmountSum(2026));
                MemberDuesYearSummary s = ds.GetMemberYearSummary(a.Id, 2026);
                Assert.Equal(12.345m, s.PaidAmountSum);
                Assert.Equal(1, s.PaidMonths);
                Assert.Equal("12.345", s.Rows[2].AmountDisplay);
            }
        }

        // ==================================================================
        // T07 “/” 与全角“／” → IsSlash=true、Amount=null、IsPaid 强制为 0（即使传入已缴）
        // ==================================================================
        [Fact]
        public void T07_Dues_Slash_Forms_ForceUnpaid()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");
                Member b = AddMember(ms, "乙");
                Member c = AddMember(ms, "丙");

                string message;
                bool ok = ds.SaveMonthBatch("2026-04", new List<DuesEditRow>
                {
                    Row(a, "/", true),
                    Row(b, "／", true),
                    Row(c, "/", false)
                }, out message);
                Assert.True(ok, message);

                foreach (Member m in new[] { a, b, c })
                {
                    DuesRecord r = ds.GetOne(m.Id, "2026-04");
                    Assert.NotNull(r);
                    Assert.True(r.IsSlash, m.Name + " 应标记为空缺 /");
                    Assert.False(r.IsPaid, m.Name + " 的 “/” 不得保存为已缴");
                    Assert.False(r.Amount.HasValue);
                    Assert.Equal(DuesState.Slash, r.State);
                    Assert.Equal("/", r.AmountDisplay);
                }

                // “/” 不进基数、不计已缴、不计未缴
                DuesMonthSummary s = ds.GetMonthSummary("2026-04");
                Assert.Equal(3, s.ScopeCount);
                Assert.Equal(3, s.SlashCount);
                Assert.Equal(0, s.BaseCount);
                Assert.Equal(0, s.PaidCount);
                Assert.Equal(0, s.UnpaidCount);
                Assert.Equal(0m, s.PaidAmountSum);
                Assert.Equal(0m, s.PayRate);
            }
        }

        // ==================================================================
        // T08 按月整表保存：任一行出错 → 返回 false、列出两条错误原因、数据库零改动
        // ==================================================================
        [Fact]
        public void T08_Dues_MonthBatch_AllOrNothing()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");
                Member b = AddMember(ms, "乙");
                Member c = AddMember(ms, "丙");
                Member d = AddMember(ms, "丁");

                // 先写入一条既有记录（30 元已缴），用于验证失败批次不会改动库中任何内容
                SaveOne(ds, "2026-05", a, "30", true);

                List<string> errors;
                string message;
                bool ok = ds.SaveMonthBatch("2026-05", new List<DuesEditRow>
                {
                    Row(a, "50", true),
                    Row(b, "abc", true),
                    Row(c, "20", false),
                    Row(d, "-5", true)
                }, out message, out errors);

                Assert.False(ok);
                Assert.Equal(2, errors.Count);
                Assert.Contains(errors, e => e.Contains("乙：") && e.Contains("abc") && e.Contains("不是有效数字"));
                Assert.Contains(errors, e => e.Contains("丁：") && e.Contains("-5") && e.Contains("不能为负数"));
                Assert.Contains("本月数据未保存", message);
                Assert.Contains("2 处问题", message);
                Assert.Contains("abc", message);
                Assert.Contains("-5", message);

                // 数据库零改动：A 仍是 30 元已缴；B/C/D 无记录；整月仍只有 1 条
                List<DuesRecord> may = ds.GetMonthRecords("2026-05");
                Assert.Single(may);
                DuesRecord ra = ds.GetOne(a.Id, "2026-05");
                Assert.NotNull(ra);
                Assert.Equal(30m, ra.Amount.Value);
                Assert.True(ra.IsPaid);
                Assert.False(ra.IsSlash);
                Assert.Null(ds.GetOne(b.Id, "2026-05"));
                Assert.Null(ds.GetOne(c.Id, "2026-05"));
                Assert.Null(ds.GetOne(d.Id, "2026-05"));
            }
        }

        // ==================================================================
        // T09 幂等 Upsert：同人同月保存两次仍只有 1 行，后值覆盖前值
        // ==================================================================
        [Fact]
        public void T09_Dues_Upsert_Idempotent()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");

                string msg;
                Assert.True(ds.SaveMonthBatch("2026-06", new List<DuesEditRow> { Row(a, "80", true) }, out msg), msg);
                Assert.True(ds.SaveMonthBatch("2026-06", new List<DuesEditRow> { Row(a, "90", true) }, out msg), msg);

                List<DuesRecord> recs = ds.GetMonthRecords("2026-06");
                Assert.Single(recs);
                Assert.Equal(a.Id, recs[0].MemberId);
                Assert.Equal(90m, recs[0].Amount.Value);
                Assert.True(recs[0].IsPaid);
                Assert.False(recs[0].IsSlash);

                // 已有记录再存空白行：更新为空白（不重复插行）
                Assert.True(ds.SaveMonthBatch("2026-06", new List<DuesEditRow> { Row(a, "", false) }, out msg), msg);
                recs = ds.GetMonthRecords("2026-06");
                Assert.Single(recs);
                Assert.False(recs[0].Amount.HasValue);
                Assert.False(recs[0].IsPaid);
                Assert.False(recs[0].IsSlash);
            }
        }

        // ==================================================================
        // T10 党员年度汇总恒等式：Paid+Unpaid+Slash=12；PaidAmountSum 精确等于原始金额之和；未填金额的已缴计 UnfilledPaidCount
        // ==================================================================
        [Fact]
        public void T10_Dues_MemberYearSummary_Identity()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");

                string msg;
                Assert.True(ds.SaveMonthBatch("2026-01", new List<DuesEditRow> { Row(a, "35.555", true) }, out msg), msg);
                Assert.True(ds.SaveMonthBatch("2026-02", new List<DuesEditRow> { Row(a, "12.34", true) }, out msg), msg);
                Assert.True(ds.SaveMonthBatch("2026-03", new List<DuesEditRow> { Row(a, "", true) }, out msg), msg);
                Assert.Contains("1 人标记已缴纳但未填金额", msg);
                Assert.True(ds.SaveMonthBatch("2026-04", new List<DuesEditRow> { Row(a, "/", true) }, out msg), msg);

                MemberDuesYearSummary s = ds.GetMemberYearSummary(a.Id, 2026);
                Assert.Equal(12, s.Rows.Count);
                Assert.Equal(3, s.PaidMonths);
                Assert.Equal(8, s.UnpaidMonths);
                Assert.Equal(1, s.SlashMonths);
                Assert.Equal(12, s.PaidMonths + s.UnpaidMonths + s.SlashMonths);
                // 35.555 + 12.34 精确等于 47.895，而不是各自舍入（如 35.56 + 12.34 = 47.90）后再相加
                Assert.Equal(47.895m, s.PaidAmountSum);
                Assert.Equal(1, s.UnfilledPaidCount);

                Assert.Equal("已缴", s.Rows[0].StatusText);
                Assert.Equal("35.555", s.Rows[0].AmountDisplay);
                Assert.Equal(35.555m, s.Rows[0].PaidAmount);
                Assert.True(s.Rows[0].IsPaid);
                Assert.True(s.Rows[0].HasRecord);

                Assert.Equal("已缴", s.Rows[1].StatusText);
                Assert.Equal("12.34", s.Rows[1].AmountDisplay);

                // 3 月：已缴但未填金额 → 计已缴人数、金额按 0、UnfilledPaidCount +1
                Assert.True(s.Rows[2].IsPaid);
                Assert.Equal("已缴", s.Rows[2].StatusText);
                Assert.Equal("", s.Rows[2].AmountDisplay);
                Assert.Equal(0m, s.Rows[2].PaidAmount);

                // 4 月：“/” 不计已缴，也不计未缴
                Assert.True(s.Rows[3].IsSlash);
                Assert.Equal("/", s.Rows[3].StatusText);
                Assert.Equal("/", s.Rows[3].AmountDisplay);

                // 未录入月份：计入未缴月数
                Assert.Equal("未录入", s.Rows[4].StatusText);
                Assert.False(s.Rows[4].HasRecord);
                Assert.Equal("", s.Rows[4].AmountDisplay);

                // 与整表（全党员记录）计算一致
                MemberDuesYearSummary s2 = ds.BuildMemberSummary(a, 2026, ds.GetYearRecords(2026));
                Assert.Equal(s.PaidAmountSum, s2.PaidAmountSum);
                Assert.Equal(s.PaidMonths, s2.PaidMonths);
                Assert.Equal(s.UnpaidMonths, s2.UnpaidMonths);
                Assert.Equal(s.SlashMonths, s2.SlashMonths);
                Assert.Equal(s.UnfilledPaidCount, s2.UnfilledPaidCount);
            }
        }

        // ==================================================================
        // T11 单月汇总口径：A 已缴 50、B 未缴、C “/” → Scope=3、Base=2、Paid=1、Unpaid=1、Slash=1、PayRate=0.5、PaidAmountSum=50；
        //     加入本月完全未录入的 D → Base=3、Unpaid=2，且 Paid+Unpaid==Base
        // ==================================================================
        [Fact]
        public void T11_Dues_MonthSummary_Counts()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "陈一");
                Member b = AddMember(ms, "李二");
                Member c = AddMember(ms, "周三");

                string msg;
                bool ok = ds.SaveMonthBatch("2026-07", new List<DuesEditRow>
                {
                    Row(a, "50", true),
                    Row(b, "30", false),
                    Row(c, "/", false)
                }, out msg);
                Assert.True(ok, msg);

                DuesMonthSummary s = ds.GetMonthSummary("2026-07");
                Assert.Equal(3, s.ScopeCount);
                Assert.Equal(2, s.BaseCount);
                Assert.Equal(1, s.PaidCount);
                Assert.Equal(1, s.UnpaidCount);
                Assert.Equal(1, s.SlashCount);
                Assert.Equal(0.5m, s.PayRate);
                Assert.Equal(50m, s.PaidAmountSum);
                Assert.Equal(0, s.UnfilledPaidCount);
                Assert.Equal("李二", s.UnpaidNamesText);
                Assert.Equal(s.BaseCount, s.PaidCount + s.UnpaidCount);
                Assert.Equal(3, s.Rows.Count);

                DuesMonthCellSummary rowA = s.Rows.First(x => x.MemberId == a.Id);
                Assert.Equal("已缴", rowA.StatusText);
                Assert.True(rowA.Paid);
                Assert.Equal("50", rowA.AmountDisplay);
                DuesMonthCellSummary rowB = s.Rows.First(x => x.MemberId == b.Id);
                Assert.Equal("未缴", rowB.StatusText);
                Assert.False(rowB.Paid);
                Assert.Equal("30", rowB.AmountDisplay);
                DuesMonthCellSummary rowC = s.Rows.First(x => x.MemberId == c.Id);
                Assert.Equal("/", rowC.StatusText);
                Assert.False(rowC.Paid);

                // 新增 D：本月完全未录入 → 计入未缴人数与基数
                Member d = AddMember(ms, "吴四");
                DuesMonthSummary s2 = ds.GetMonthSummary("2026-07");
                Assert.Equal(4, s2.ScopeCount);
                Assert.Equal(3, s2.BaseCount);
                Assert.Equal(1, s2.PaidCount);
                Assert.Equal(2, s2.UnpaidCount);
                Assert.Equal(1, s2.SlashCount);
                Assert.Equal(s2.BaseCount, s2.PaidCount + s2.UnpaidCount);
                Assert.Equal(1m / 3m, s2.PayRate);
                Assert.Contains("李二", s2.UnpaidNamesText);
                Assert.Contains("吴四", s2.UnpaidNamesText);
                DuesMonthCellSummary rowD = s2.Rows.First(x => x.MemberId == d.Id);
                Assert.Equal("未录入", rowD.StatusText);
                Assert.False(rowD.Paid);
                Assert.Equal("", rowD.AmountDisplay);
            }
        }

        // ==================================================================
        // T12 汇总默认范围仅统计未转出党员；includeTransferred=true 时纳入已转出党员，
        //     且已转出党员未标“/”的未录入月依然计未缴
        // ==================================================================
        [Fact]
        public void T12_Dues_DefaultScope_ExcludesTransferred()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                DateTime join = new DateTime(2025, 1, 1);
                Member a = AddMember(ms, "在册甲", null, join, join, null);
                Member b = AddMember(ms, "转出乙", null, join, join, new DateTime(2026, 5, 31));
                Member c = AddMember(ms, "转出丙", null, join, join, new DateTime(2026, 6, 30));

                string msg;
                Assert.True(ds.SaveMonthBatch("2026-07", new List<DuesEditRow>
                {
                    Row(a, "50", true),
                    Row(b, "40", true)
                }, out msg), msg);

                // 默认范围
                Assert.Single(ds.ResolveScopeMembers(false));
                Assert.Equal(3, ds.ResolveScopeMembers(true).Count);
                DuesMonthSummary def = ds.GetMonthSummary("2026-07");
                Assert.Equal(1, def.ScopeCount);
                Assert.Equal(1, def.BaseCount);
                Assert.Equal(1, def.PaidCount);
                Assert.Equal(0, def.UnpaidCount);
                Assert.Equal(50m, def.PaidAmountSum);
                Assert.DoesNotContain(def.Rows, x => x.MemberId == b.Id || x.MemberId == c.Id);

                // 包含已转出党员
                DuesMonthSummary all = ds.GetMonthSummary("2026-07", true);
                Assert.Equal(3, all.ScopeCount);
                Assert.Equal(3, all.BaseCount);
                Assert.Equal(2, all.PaidCount);
                Assert.Equal(1, all.UnpaidCount);
                Assert.Equal(90m, all.PaidAmountSum);
                Assert.Equal(all.BaseCount, all.PaidCount + all.UnpaidCount);
                Assert.DoesNotContain("转出乙", all.UnpaidNamesText);
                Assert.Contains("转出丙", all.UnpaidNamesText);
                DuesMonthCellSummary rowC = all.Rows.First(x => x.MemberId == c.Id);
                Assert.Equal("未录入", rowC.StatusText);
                Assert.False(rowC.Paid);
                DuesMonthCellSummary rowB = all.Rows.First(x => x.MemberId == b.Id);
                Assert.Equal("已缴", rowB.StatusText);
                Assert.True(rowB.Paid);
            }
        }

        // ==================================================================
        // T13 支部年度汇总对账：TotalPaidAmount == Σ PaidAmountSum；人次恒等式；且不含上一年度记录
        // ==================================================================
        [Fact]
        public void T13_Dues_BranchYearSummary_Reconciles()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                Member a = AddMember(ms, "甲");
                Member b = AddMember(ms, "乙");
                Member c = AddMember(ms, "丙");

                string msg;
                Assert.True(ds.SaveMonthBatch("2026-01", new List<DuesEditRow>
                {
                    Row(a, "50", true), Row(b, "/", false), Row(c, "20", false)
                }, out msg), msg);
                Assert.True(ds.SaveMonthBatch("2026-02", new List<DuesEditRow>
                {
                    Row(a, "35.555", true), Row(b, "10", true), Row(c, "/", false)
                }, out msg), msg);
                Assert.True(ds.SaveMonthBatch("2026-03", new List<DuesEditRow>
                {
                    Row(a, "", true), Row(b, "/", false), Row(c, "30", true)
                }, out msg), msg);
                // 上一年度记录只属于 2025，不得混入 2026
                Assert.True(ds.SaveMonthBatch("2025-12", new List<DuesEditRow>
                {
                    Row(a, "99", true)
                }, out msg), msg);

                BranchYearDuesSummary y = ds.GetBranchYearSummary(2026);
                Assert.Equal(12, y.MonthlyRows.Count);
                Assert.Equal(3, y.MemberSummaries.Count);

                Assert.Equal(125.555m, y.TotalPaidAmount);
                Assert.Equal(5, y.TotalPaidPersonTimes);
                Assert.Equal(28, y.TotalUnpaidPersonTimes);
                Assert.Equal(3, y.TotalSlashPersonTimes);
                Assert.Equal(33, y.TotalBasePersonTimes);
                Assert.Equal((decimal)5 / 33m, y.OverallPayRate);

                // 对账：按人合计 == 按月合计 == 总计
                Assert.Equal(y.TotalPaidAmount, y.MemberSummaries.Sum(x => x.PaidAmountSum));
                Assert.Equal(y.TotalPaidPersonTimes, y.MemberSummaries.Sum(x => x.PaidMonths));
                Assert.Equal(y.TotalUnpaidPersonTimes, y.MemberSummaries.Sum(x => x.UnpaidMonths));
                Assert.Equal(y.TotalSlashPersonTimes, y.MemberSummaries.Sum(x => x.SlashMonths));
                Assert.Equal(y.TotalBasePersonTimes, y.MemberSummaries.Sum(x => x.PaidMonths + x.UnpaidMonths));
                Assert.Equal(y.TotalPaidAmount, y.MonthlyRows.Sum(x => x.PaidAmountSum));
                Assert.Equal(y.TotalPaidPersonTimes, y.MonthlyRows.Sum(x => x.PaidCount));
                Assert.Equal(y.TotalUnpaidPersonTimes, y.MonthlyRows.Sum(x => x.UnpaidCount));
                Assert.Equal(y.TotalSlashPersonTimes, y.MonthlyRows.Sum(x => x.SlashCount));
                // 三天性恒等式：每人 12 个月 → 总人次 = 人数 × 12
                Assert.Equal(12 * 3, y.TotalPaidPersonTimes + y.TotalUnpaidPersonTimes + y.TotalSlashPersonTimes);

                // 逐月核对
                Assert.Equal(1, y.MonthlyRows[0].PaidCount);
                Assert.Equal(1, y.MonthlyRows[0].UnpaidCount);
                Assert.Equal(1, y.MonthlyRows[0].SlashCount);
                Assert.Equal(50m, y.MonthlyRows[0].PaidAmountSum);
                Assert.Equal(2, y.MonthlyRows[1].PaidCount);
                Assert.Equal(0, y.MonthlyRows[1].UnpaidCount);
                Assert.Equal(1, y.MonthlyRows[1].SlashCount);
                Assert.Equal(45.555m, y.MonthlyRows[1].PaidAmountSum);
                Assert.Equal(2, y.MonthlyRows[2].PaidCount);
                Assert.Equal(1, y.MonthlyRows[2].SlashCount);
                Assert.Equal(30m, y.MonthlyRows[2].PaidAmountSum);
                for (int m = 3; m < 12; m++)
                {
                    Assert.Equal(0, y.MonthlyRows[m].PaidCount);
                    Assert.Equal(3, y.MonthlyRows[m].UnpaidCount);
                    Assert.Equal(0, y.MonthlyRows[m].SlashCount);
                    Assert.Equal(3, y.MonthlyRows[m].BaseCount);
                }

                // 逐人核对
                MemberDuesYearSummary sa = y.MemberSummaries.First(x => x.MemberId == a.Id);
                Assert.Equal(3, sa.PaidMonths);
                Assert.Equal(9, sa.UnpaidMonths);
                Assert.Equal(0, sa.SlashMonths);
                Assert.Equal(85.555m, sa.PaidAmountSum);
                Assert.Equal(1, sa.UnfilledPaidCount);
                Assert.Equal(12, sa.PaidMonths + sa.UnpaidMonths + sa.SlashMonths);

                MemberDuesYearSummary sb = y.MemberSummaries.First(x => x.MemberId == b.Id);
                Assert.Equal(1, sb.PaidMonths);
                Assert.Equal(9, sb.UnpaidMonths);
                Assert.Equal(2, sb.SlashMonths);
                Assert.Equal(10m, sb.PaidAmountSum);
                Assert.Equal(12, sb.PaidMonths + sb.UnpaidMonths + sb.SlashMonths);

                MemberDuesYearSummary sc = y.MemberSummaries.First(x => x.MemberId == c.Id);
                Assert.Equal(1, sc.PaidMonths);
                Assert.Equal(10, sc.UnpaidMonths);
                Assert.Equal(1, sc.SlashMonths);
                Assert.Equal(30m, sc.PaidAmountSum);
                Assert.Equal(12, sc.PaidMonths + sc.UnpaidMonths + sc.SlashMonths);

                // 2025 年汇总只包含 2025-12 的 99 元
                BranchYearDuesSummary y2025 = ds.GetBranchYearSummary(2025);
                Assert.Equal(99m, y2025.TotalPaidAmount);
                Assert.Equal(1, y2025.TotalPaidPersonTimes);
            }
        }

        // ==================================================================
        // T14 连续未缴：“/” 跳过不计且不打断链条；已缴月终止链条
        //     今天 2026-07-15：2026-06 未缴、2026-05 "/"、2026-04 未缴、2026-03 已缴 → 连续 2 个月（2026-06、2026-04）
        // ==================================================================
        [Fact]
        public void T14_Dues_Arrears_SlashSkipped_NotBreaking()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                DateTime join = new DateTime(2026, 3, 1);
                Member a = AddMember(ms, "甲", null, join, join, null);

                SaveOne(ds, "2026-03", a, "12", true);
                SaveOne(ds, "2026-04", a, "10", false);
                SaveOne(ds, "2026-05", a, "/", false);
                SaveOne(ds, "2026-06", a, "10", false);

                DateTime today = new DateTime(2026, 7, 15);
                DuesArrearsInfo info = ds.EvaluateArrears(a, today);
                Assert.Equal(2, info.StreakMonths);
                Assert.Equal(new[] { "2026-06", "2026-04" }, info.UnpaidMonthList.ToArray());
                Assert.DoesNotContain("2026-05", info.UnpaidMonthList);
                Assert.DoesNotContain("2026-03", info.UnpaidMonthList);
                Assert.Equal("None", info.Level); // 2 < 默认 Warn1=3
                Assert.Contains("连续 2 个统计月份未缴纳党费", info.DisplayText);

                // 走数据库取数的重载结果一致
                DuesArrearsInfo info2 = ds.EvaluateArrears(ms.GetById(a.Id), today);
                Assert.Equal(2, info2.StreakMonths);
                Assert.Equal(new[] { "2026-06", "2026-04" }, info2.UnpaidMonthList.ToArray());
            }
        }

        // ==================================================================
        // T15 连续未缴：遇到已缴月即终止，不再向更早月份追溯
        //     2026-06、2026-05 未缴、2026-04 已缴、2026-03 未缴 → 连续 2 个月
        // ==================================================================
        [Fact]
        public void T15_Dues_Arrears_StopsAtPaid()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                DateTime join = new DateTime(2026, 1, 1);
                Member a = AddMember(ms, "甲", null, join, join, null);

                SaveOne(ds, "2026-06", a, "10", false);
                SaveOne(ds, "2026-05", a, "10", false);
                SaveOne(ds, "2026-04", a, "10", true);
                SaveOne(ds, "2026-03", a, "10", false);

                DuesArrearsInfo info = ds.EvaluateArrears(a, new DateTime(2026, 7, 15));
                Assert.Equal(2, info.StreakMonths);
                Assert.Equal(new[] { "2026-06", "2026-05" }, info.UnpaidMonthList.ToArray());
                Assert.DoesNotContain("2026-04", info.UnpaidMonthList);
                Assert.DoesNotContain("2026-03", info.UnpaidMonthList);
            }
        }

        // ==================================================================
        // T16 当月不计入连续未缴：today=2026-07-01 或 2026-07-31 都只从 2026-06 起算
        // ==================================================================
        [Fact]
        public void T16_Dues_Arrears_PreviousCompleteMonthOnly()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                DateTime join = new DateTime(2025, 1, 1);
                Member a = AddMember(ms, "甲", null, join, join, null);

                SaveOne(ds, "2026-05", a, "10", true);
                SaveOne(ds, "2026-06", a, "10", false);

                foreach (DateTime today in new[] { new DateTime(2026, 7, 1), new DateTime(2026, 7, 31) })
                {
                    DuesArrearsInfo info = ds.EvaluateArrears(a, today);
                    Assert.Equal(1, info.StreakMonths);
                    Assert.Equal(new[] { "2026-06" }, info.UnpaidMonthList.ToArray());
                    Assert.DoesNotContain("2026-07", info.UnpaidMonthList);
                }

                // 即便“进行中的当月”已经录了未缴，也仍然不计入
                SaveOne(ds, "2026-07", a, "10", false);
                DuesArrearsInfo info3 = ds.EvaluateArrears(a, new DateTime(2026, 7, 31));
                Assert.Equal(1, info3.StreakMonths);
                Assert.Equal(new[] { "2026-06" }, info3.UnpaidMonthList.ToArray());
                Assert.DoesNotContain("2026-07", info3.UnpaidMonthList);
            }
        }

        // ==================================================================
        // T17 连续未缴下限：入党日期 2026-04-10 → 不向 2026-03 及更早追溯；
        //     转出党员（LeaveBranchDate 有值）→ Level="None"
        // ==================================================================
        [Fact]
        public void T17_Dues_Arrears_JoinDateBound_And_TransferredNone()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);

                // 入党日期 2026-04-10，无任何党费记录；起点为 2026-04，只倒推 06、05、04 三个月
                Member a = AddMember(ms, "甲", null, new DateTime(2026, 4, 10), null, null);
                DuesArrearsInfo info = ds.EvaluateArrears(a, new DateTime(2026, 7, 15));
                Assert.Equal(3, info.StreakMonths);
                Assert.Equal(new[] { "2026-06", "2026-05", "2026-04" }, info.UnpaidMonthList.ToArray());
                Assert.DoesNotContain("2026-03", info.UnpaidMonthList);
                Assert.DoesNotContain("2026-02", info.UnpaidMonthList);
                Assert.Equal("Warn", info.Level); // 3 ≥ 默认 Warn1=3，且 < Warn2=5

                // 进入本支部日期更晚时以较晚者为准
                Member b = AddMember(ms, "乙", null, new DateTime(2025, 1, 1), new DateTime(2026, 5, 20), null);
                DuesArrearsInfo info2 = ds.EvaluateArrears(b, new DateTime(2026, 7, 15));
                Assert.Equal(2, info2.StreakMonths);
                Assert.Equal(new[] { "2026-06", "2026-05" }, info2.UnpaidMonthList.ToArray());

                // 已转出党员：不参与连续未缴提醒
                Member c = AddMember(ms, "丙", null, new DateTime(2025, 1, 1), new DateTime(2025, 1, 1), new DateTime(2026, 6, 30));
                DuesArrearsInfo info3 = ds.EvaluateArrears(c, new DateTime(2026, 7, 15));
                Assert.Equal("None", info3.Level);
                Assert.Equal(0, info3.StreakMonths);
                Assert.Empty(info3.UnpaidMonthList);
            }
        }

        // ==================================================================
        // T18 党费登记与经费收支互相独立：保存/清空党费前后 FundTransaction 行数与金额合计不变
        // ==================================================================
        [Fact]
        public void T18_Dues_IndependentFromFunds()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var ds = new DuesService(env.Db);
                var fs = new FundService(env.Db);
                Member a = AddMember(ms, "甲");

                // 先手工记一笔党费账别的收入流水
                FundCategory cat = fs.GetCategories(FundTypes.DF, FundDirections.In)
                    .FirstOrDefault(x => x.Name == "党员党费收入");
                Assert.NotNull(cat);
                long txId = fs.Save(new FundTransaction
                {
                    FundType = FundTypes.DF,
                    Direction = FundDirections.In,
                    CategoryId = cat.Id,
                    BizDate = new DateTime(2026, 7, 5),
                    Amount = 100m,
                    Summary = "手工登记党费收入"
                });
                Assert.True(txId > 0);

                List<FundTransaction> before = fs.GetTransactions(null, null, null, null, null, null, true);
                Assert.Single(before);
                List<string> beforeSnapshot = before.Select(x => x.Id + ":" + x.Amount + ":" + x.Direction).ToList();
                decimal balanceBefore = fs.GetCurrentBalance(FundTypes.DF);
                Assert.Equal(100m, balanceBefore);
                // 经费流水不会自动计入党员党费登记统计
                Assert.Equal(0m, ds.GetYearPaidAmountSum(2026));

                // 保存党费登记
                string msg;
                Assert.True(ds.SaveMonthBatch("2026-07", new List<DuesEditRow> { Row(a, "50", true) }, out msg), msg);

                List<FundTransaction> after = fs.GetTransactions(null, null, null, null, null, null, true);
                Assert.Equal(before.Count, after.Count);
                Assert.Equal(beforeSnapshot, after.Select(x => x.Id + ":" + x.Amount + ":" + x.Direction).ToList());
                Assert.Equal(balanceBefore, fs.GetCurrentBalance(FundTypes.DF));
                Assert.Single(fs.GetTransactions(null, null, null, null, null, null, true));
                // 党费统计只认 DuesRecord：已缴 50，不会把 100 元经费收入混进来
                Assert.Equal(50m, ds.GetYearPaidAmountSum(2026));
                Assert.Equal(50m, ds.GetMonthSummary("2026-07").PaidAmountSum);
                Assert.Equal(50m, ds.GetBranchYearSummary(2026).TotalPaidAmount);

                // 把党费记录清空为空白后，经费流水与余额仍然不变
                Assert.True(ds.SaveMonthBatch("2026-07", new List<DuesEditRow> { Row(a, "", false) }, out msg), msg);
                Assert.Equal(0m, ds.GetMonthSummary("2026-07").PaidAmountSum);
                Assert.Equal(0m, ds.GetYearPaidAmountSum(2026));
                List<FundTransaction> cleared = fs.GetTransactions(null, null, null, null, null, null, true);
                Assert.Equal(beforeSnapshot, cleared.Select(x => x.Id + ":" + x.Amount + ":" + x.Direction).ToList());
                Assert.Equal(balanceBefore, fs.GetCurrentBalance(FundTypes.DF));
            }
        }

        // ==================================================================
        // T19 组织生活未参加统计：无会月份跳过；“计划中”“已开展但不计组织生活”的活动不算适用活动
        //     9 月有会未参加、10 月无已开展适用会议、11 月有会未参加（当前 12 月）→ MissedMonths == 2
        // ==================================================================
        [Fact]
        public void T19_OrgLife_MissedMonths_SkipsNoMeetingMonths()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var att = new AttendanceAnalysisService(env.Db);
                DateTime join = new DateTime(2026, 9, 1);
                Member a = AddMember(ms, "甲", null, join, join, null);

                // 9 月：已开展、计入组织生活、应到未到 → 计入
                long sepId = acts.SaveActivity(NewDoneActivity("2026年9月党课",
                    new DateTime(2026, 9, 10, 9, 0, 0), new[] { NewAttendee(a, false) }));
                // 10 月只有计划中的活动 → 尚未开展，不适用
                long octPlanId = acts.SaveActivity(NewPlanActivity("2026年10月主题党日（计划）",
                    new DateTime(2026, 10, 10, 9, 0, 0), new[] { NewAttendee(a, true) }));
                // 10 月还有一场已开展、但不计入组织生活的集中学习 → 不适用
                long octNotCountedId = acts.SaveActivity(NewDoneActivity("2026年10月集中学习（不计组织生活）",
                    new DateTime(2026, 10, 20, 9, 0, 0), new[] { NewAttendee(a, false) }, false, ActivityTypes.GroupStudy));
                // 11 月：已开展、计入组织生活、应到未到 → 计入
                long novId = acts.SaveActivity(NewDoneActivity("2026年11月党课",
                    new DateTime(2026, 11, 10, 9, 0, 0), new[] { NewAttendee(a, false) }));
                Assert.True(sepId > 0 && octPlanId > 0 && octNotCountedId > 0 && novId > 0);

                DateTime today = new DateTime(2026, 12, 15);
                AttendanceEvaluation ev = att.EvaluateForMember(a.Id, today);
                Assert.Equal(2, ev.MissedMonths);
                Assert.Equal(new[] { "2026-11", "2026-09" }, ev.MissedMonthList.ToArray());
                Assert.DoesNotContain("2026-10", ev.MissedMonthList);
                Assert.DoesNotContain("2026-12", ev.MissedMonthList);
                Assert.Equal("None", ev.Level); // 2 < 默认 OrgLifeWarnMonths=5
                Assert.False(ev.ShouldRemind);
                Assert.False(ev.CurrentMonthAttended);
            }
        }

        // ==================================================================
        // T20 组织生活豁免与提醒：豁免月跳过不清零不打断；本月参加过至少 1 场适用活动
        //     → CurrentMonthAttended=true；转出后 ShouldRemind=false
        // ==================================================================
        [Fact]
        public void T20_OrgLife_ExemptionSkip_CurrentMonthAttended_TransferredNoRemind()
        {
            using (var env = new TestEnv())
            {
                var ms = new MemberService(env.Db);
                var acts = new ActivityService(env.Db);
                var att = new AttendanceAnalysisService(env.Db);
                var settings = new SettingsService(env.Db);
                DateTime join = new DateTime(2026, 7, 1);
                Member a = AddMember(ms, "甲", null, join, join, null);

                // 8 月未参加；9、10 月未参加但在豁免区间内；11 月未参加；12 月（当月）参加
                Assert.True(acts.SaveActivity(NewDoneActivity("2026年8月主题党日", new DateTime(2026, 8, 10, 9, 0, 0),
                    new[] { NewAttendee(a, false) })) > 0);
                Assert.True(acts.SaveActivity(NewDoneActivity("2026年9月主题党日", new DateTime(2026, 9, 10, 9, 0, 0),
                    new[] { NewAttendee(a, false) })) > 0);
                Assert.True(acts.SaveActivity(NewDoneActivity("2026年10月主题党日", new DateTime(2026, 10, 10, 9, 0, 0),
                    new[] { NewAttendee(a, false) })) > 0);
                Assert.True(acts.SaveActivity(NewDoneActivity("2026年11月主题党日", new DateTime(2026, 11, 12, 9, 0, 0),
                    new[] { NewAttendee(a, false) })) > 0);
                Assert.True(acts.SaveActivity(NewDoneActivity("2026年12月主题党日", new DateTime(2026, 12, 5, 9, 0, 0),
                    new[] { NewAttendee(a, true) })) > 0);

                // 豁免区间 2026-09 ~ 2026-10
                long exId = att.InsertExemption(new AttendanceExemption
                {
                    MemberId = a.Id,
                    StartMonth = "2026-09",
                    EndMonth = "2026-10",
                    Reason = "外派学习"
                });
                Assert.True(exId > 0);
                List<AttendanceExemption> exs = att.GetExemptions(a.Id);
                Assert.Single(exs);
                Assert.True(exs[0].IsMonthCovered("2026-09"));
                Assert.True(exs[0].IsMonthCovered("2026-10"));
                Assert.False(exs[0].IsMonthCovered("2026-11"));
                Assert.False(exs[0].IsMonthCovered("2026-08"));

                // 把 Warn 阈值调为 2，便于同时验证 Level / ShouldRemind 与提醒清单
                settings.Set("OrgLifeWarnMonths", "2");

                DateTime today = new DateTime(2026, 12, 15);
                AttendanceEvaluation ev = att.EvaluateForMember(a.Id, today);
                // 11 月、8 月各计 1；9、10 月豁免跳过：“跳过”既不计入也不清零已累计的 1 个月
                // （若豁免月清空计数，则只能得到 1 个月；若豁免月不跳过，则 9、10 月会被计入）
                Assert.Equal(2, ev.MissedMonths);
                Assert.Equal(new[] { "2026-11", "2026-08" }, ev.MissedMonthList.ToArray());
                Assert.DoesNotContain("2026-09", ev.MissedMonthList);
                Assert.DoesNotContain("2026-10", ev.MissedMonthList);
                Assert.Equal("Warn", ev.Level);
                Assert.True(ev.ShouldRemind);
                Assert.Contains("连续 2 个有会月份未参加组织生活", ev.DisplayText);

                // 本月（2026-12）参加过 1 场适用活动 → CurrentMonthAttended=true
                Assert.True(ev.CurrentMonthAttended);

                // 提醒清单也包含该党员的组织生活提醒
                List<ReminderItem> reminders = new ReminderService(env.Db).BuildOrgLifeAbsence(today);
                Assert.Contains(reminders, i => i.Category == ReminderService.CategoryOrgLifeAbsence
                                                && i.MemberId.HasValue && i.MemberId.Value == a.Id);

                // 转出本支部（LeaveBranchDate 有值）→ 不参与预警、不再提醒
                Member cur = ms.GetById(a.Id);
                cur.LeaveBranchDate = new DateTime(2026, 12, 20);
                ms.Save(cur);

                AttendanceEvaluation ev2 = att.EvaluateForMember(a.Id, today);
                Assert.False(ev2.ShouldRemind);
                Assert.Equal("None", ev2.Level);
                List<ReminderItem> reminders2 = new ReminderService(env.Db).BuildOrgLifeAbsence(today);
                Assert.DoesNotContain(reminders2, i => i.MemberId.HasValue && i.MemberId.Value == a.Id);
            }
        }
    }
}
