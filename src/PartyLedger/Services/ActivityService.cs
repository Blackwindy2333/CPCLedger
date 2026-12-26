using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Linq;
using System.Text;
using PartyLedger.Core;
using PartyLedger.Data;
using PartyLedger.Models;
using PartyLedger.Utils;

namespace PartyLedger.Services
{
    /// <summary>支部委员会成员名单文本解析：按换行 / 顿号 / 逗号拆分 → Trim → 去空 → 去重（保序）。</summary>
    public static class CommitteeMemberNamesHelper
    {
        private static readonly string[] Separators = new string[] { "\r\n", "\n", "\r", "、", "，", "," };

        public static List<string> Parse(string raw)
        {
            List<string> result = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return result;
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            string[] parts = raw.Split(Separators, StringSplitOptions.None);
            for (int i = 0; i < parts.Length; i++)
            {
                string name = parts[i].Trim();
                if (name.Length == 0) continue;
                if (seen.Add(name)) result.Add(name);
            }
            return result;
        }
    }

    /// <summary>
    /// 会议、学习和活动服务（含支部委员会）：活动类型字典读取、Validate / Save 级联（出席人员与民主评议）、
    /// 删除规则（关联收支仅解除关联）、默认在册党员带入、支委名单带入、统一状态规则、组织生活与支委会统计、复制为计划。
    /// </summary>
    public class ActivityService
    {
        public const string AllIncludeCommittee = "ALL_INCLUDE_COMMITTEE";
        public const string CommitteeTypeName = "支部委员会会议";

        private readonly DbContext _db;
        private readonly ActivityRepo _activityRepo;
        private readonly MemberRepo _memberRepo;
        private readonly ActivityTypeDictRepo _typeRepo;
        private readonly SettingsService _settings;

        public ActivityService(DbContext db = null)
        {
            _db = db ?? new DbContext();
            _activityRepo = new ActivityRepo(_db);
            _memberRepo = new MemberRepo(_db);
            _typeRepo = new ActivityTypeDictRepo(_db);
            _settings = new SettingsService(_db);
        }

        private static string Clean(string s) { return (s ?? "").Trim(); }

        // ================================================================== 活动类型字典

        /// <summary>活动类型列表（onlyActive=true 只返回启用的类型）。</summary>
        public List<ActivityTypeDict> GetActivityTypes(bool onlyActive = true)
        {
            return _typeRepo.GetAll(onlyActive) ?? new List<ActivityTypeDict>();
        }

        /// <summary>活动类型筛选下拉选项：启用中的类型，排除「支部委员会会议」（支委会走独立页面/独立筛选项）。</summary>
        public List<ActivityTypeDict> GetActivityTypeFilterOptions()
        {
            return GetActivityTypes(true).Where(t => t != null && t.TypeCode != ActivityTypes.BranchCommittee).ToList();
        }

        public ActivityTypeDict GetActivityTypeByCode(string code)
        {
            return _typeRepo.GetByCode((code ?? "").Trim());
        }

        public bool ActivityTypeNameExists(string name, string excludeCode = null)
        {
            return _typeRepo.NameExists(name, excludeCode);
        }

        private string GenerateCustomTypeCode()
        {
            for (int i = 0; i < 20; i++)
            {
                string code = "Custom_" + Guid.NewGuid().ToString("N").Substring(0, 8);
                if (_typeRepo.GetByCode(code) == null) return code;
            }
            return "Custom_" + Guid.NewGuid().ToString("N");
        }

        /// <summary>
        /// 新增或编辑活动类型。TypeCode 不存在/为空 → 新增自定义类型（自动生成 Custom_xxxxxxxx，返回并回填 TypeCode）；
        /// 已存在 → 改名 / 更新默认计入组织生活（保留原 IsBuiltin、IsActive、TypeCode）。
        /// 重名、名称为空等抛 BusinessException。
        /// </summary>
        public string SaveActivityType(ActivityTypeDict d)
        {
            if (d == null) throw new BusinessException("活动类型数据不能为空。");
            string code = Clean(d.TypeCode);
            string name = Clean(d.TypeName);
            if (name.Length == 0) throw new BusinessException("类型名称不能为空。");
            if (name.Length > 50) throw new BusinessException("类型名称不能超过 50 个字。");

            ActivityTypeDict existing = code.Length > 0 ? _typeRepo.GetByCode(code) : null;
            if (existing == null)
            {
                if (_typeRepo.NameExists(name, null))
                    throw new BusinessException("已存在同名会议类型「" + name + "」，请换一个名称。");
                d.TypeCode = GenerateCustomTypeCode();
                d.TypeName = name;
                d.Remark = Clean(d.Remark);
                d.IsBuiltin = false;
                d.IsActive = true;
                if (d.SortOrder <= 0)
                {
                    List<ActivityTypeDict> all = _typeRepo.GetAll(false) ?? new List<ActivityTypeDict>();
                    d.SortOrder = all.Count == 0 ? 10 : all.Max(x => x.SortOrder) + 10;
                }
                _typeRepo.Insert(d);
                Logger.Info("新增自定义活动类型 TypeCode=" + d.TypeCode + "，名称=" + name);
                return d.TypeCode;
            }

            if (_typeRepo.NameExists(name, code))
                throw new BusinessException("已存在同名会议类型「" + name + "」，请换一个名称。");

            d.TypeCode = code;
            d.TypeName = name;
            d.IsBuiltin = existing.IsBuiltin;
            d.IsActive = existing.IsActive;
            d.Remark = d.Remark == null ? (existing.Remark ?? "") : Clean(d.Remark);
            if (d.SortOrder <= 0) d.SortOrder = existing.SortOrder;

            _typeRepo.Update(d);
            Logger.Info("修改活动类型 TypeCode=" + code + "，名称=" + name);
            return code;
        }

        public void SetActivityTypeActive(string code, bool active)
        {
            string c = Clean(code);
            ActivityTypeDict existing = _typeRepo.GetByCode(c);
            if (existing == null) throw new BusinessException("活动类型不存在或已被删除，请刷新后重试。");
            _typeRepo.SetActive(c, active);
            Logger.Info((active ? "启用" : "停用") + "活动类型 TypeCode=" + c + "，名称=" + existing.TypeName);
        }

        /// <summary>删除自定义活动类型：内置类型或已被活动引用时抛 BusinessException（提示改为停用）。</summary>
        public void DeleteActivityType(string code)
        {
            _typeRepo.DeleteIfUnused(Clean(code));
        }

        // ================================================================== 校验

        private void ValidateReviewsOrThrow(Activity a)
        {
            List<DemocraticReview> reviews = a.Reviews ?? new List<DemocraticReview>();
            string typeCode = Clean(a.TypeCode);
            if (typeCode != ActivityTypes.DemocraticReview)
            {
                if (reviews.Count > 0)
                    throw new BusinessException("民主评议结果只能保存到「民主评议党员」类型的活动中，其它类型活动不能带评议记录。");
                return;
            }

            List<string> messages = new List<string>();
            HashSet<long> seen = new HashSet<long>();
            for (int i = 0; i < reviews.Count; i++)
            {
                DemocraticReview r = reviews[i];
                if (r == null) { messages.Add("第 " + (i + 1) + " 条评议记录为空，请删除该行。"); continue; }
                string who = "第 " + (i + 1) + " 条评议";
                Member m = r.MemberId > 0 ? _memberRepo.GetById(r.MemberId) : null;
                if (m == null)
                {
                    messages.Add(who + "：未选择党员或所选党员不存在，请重新选择。");
                }
                else
                {
                    who = "党员「" + m.Name + "」的评议";
                    if (!seen.Add(r.MemberId)) messages.Add(who + "重复出现，同一党员在本次民主评议中只能填写一条记录。");
                }

                string grade = Clean(r.Grade);
                if (grade.Length == 0) messages.Add(who + "：评定等次不能为空，请选择优秀、合格、基本合格或不合格。");
                else if (!ReviewGrades.All.Contains(grade)) messages.Add(who + "：评定等次「" + grade + "」无效，只能为优秀、合格、基本合格或不合格。");

                if (r.ExcellentVotes.HasValue && r.ExcellentVotes.Value < 0) messages.Add(who + "：优秀票数不能为负数。");
                if (r.QualifiedVotes.HasValue && r.QualifiedVotes.Value < 0) messages.Add(who + "：合格票数不能为负数。");
                if (r.BasicQualifiedVotes.HasValue && r.BasicQualifiedVotes.Value < 0) messages.Add(who + "：基本合格票数不能为负数。");
                if (r.UnqualifiedVotes.HasValue && r.UnqualifiedVotes.Value < 0) messages.Add(who + "：不合格票数不能为负数。");
            }
            if (messages.Count > 0)
                throw new BusinessException("民主评议记录不符合要求：\r\n" + string.Join("\r\n", messages.ToArray()));
        }

        /// <summary>
        /// 活动校验：硬阻断进 errors（返回 false）；软提示进 warnings（可确认后保存，不影响返回值）。
        /// 民主评议规则违规（非民主评议类型带评议记录 / 民主评议的等次缺失或非法、党员无效或重复、票数为负）
        /// 依规格抛 BusinessException，而不是写入 errors。调用方需 try/catch。
        /// </summary>
        public bool Validate(Activity a, out List<string> errors, out List<string> warnings)
        {
            errors = new List<string>();
            warnings = new List<string>();
            if (a == null) { errors.Add("活动数据不能为空。"); return false; }

            List<ActivityAttendee> attendees = a.Attendees ?? new List<ActivityAttendee>();
            ValidateReviewsOrThrow(a);

            string title = Clean(a.Title);
            if (title.Length == 0) errors.Add("活动标题（会议/活动名称或主题）不能为空。");
            else if (title.Length > 200) errors.Add("活动标题不能超过 200 个字。");

            if (a.StartTime == default(DateTime)) errors.Add("活动开始时间无效，请重新选择。");
            if (a.EndTime.HasValue && a.EndTime.Value <= a.StartTime) errors.Add("结束时间必须晚于开始时间。");

            string status = Clean(a.Status);
            if (status.Length == 0) status = ActivityStatus.Plan;
            if (status != ActivityStatus.Plan && status != ActivityStatus.Done && status != ActivityStatus.Cancelled)
                errors.Add("活动状态无效，只能为计划中、已开展或已取消。");

            string typeCode = Clean(a.TypeCode);
            if (typeCode.Length == 0)
            {
                errors.Add("请选择活动类型。");
            }
            else
            {
                ActivityTypeDict type = _typeRepo.GetByCode(typeCode);
                if (type == null)
                {
                    errors.Add("活动类型不存在或已被删除，请重新选择活动类型。");
                }
                else if (!type.IsActive)
                {
                    bool historical = false;
                    if (a.Id > 0)
                    {
                        Activity old = _activityRepo.GetById(a.Id);
                        historical = old != null && Clean(old.TypeCode) == typeCode;
                    }
                    if (!historical) errors.Add("活动类型「" + type.TypeName + "」已停用，请选择其它启用中的活动类型。");
                }
            }

            if (status == ActivityStatus.Done && Clean(a.Content).Length == 0)
                errors.Add("活动状态为「已开展」时，会议/活动主要内容不能为空，请填写后再保存。");

            // 出席人员
            HashSet<long> seenMembers = new HashSet<long>();
            for (int i = 0; i < attendees.Count; i++)
            {
                ActivityAttendee at = attendees[i];
                if (at == null) continue;
                string who = Clean(at.MemberName).Length > 0 ? "「" + Clean(at.MemberName) + "」" : ("第 " + (i + 1) + " 行出席人员");
                if (at.MemberId.HasValue)
                {
                    if (at.MemberId.Value <= 0)
                        errors.Add(who + "关联的党员无效，请删除该行后重新带入。");
                    else if (!seenMembers.Add(at.MemberId.Value))
                        errors.Add("出席名单中的党员" + who + "重复出现，请删除重复行。");
                }
                else if (at.ShouldAttend)
                {
                    errors.Add("临时参会人员" + who + "未关联党员档案，不能计入应到人数，请取消其「应到」勾选（或将姓名加入党员档案后重新带入）。");
                }

                if (status == ActivityStatus.Done && at.ShouldAttend && !at.IsPresent && Clean(at.AbsenceReason).Length == 0)
                    errors.Add(who + "应到但未到，请填写缺席原因（或取消其「应到」勾选）。");
            }

            // 尚未开展（计划中 / 已取消）：缺席原因暂不阻断保存，仅作软提示。
            if (status != ActivityStatus.Done)
            {
                for (int i = 0; i < attendees.Count; i++)
                {
                    ActivityAttendee at = attendees[i];
                    if (at != null && at.ShouldAttend && !at.IsPresent && Clean(at.AbsenceReason).Length == 0)
                    {
                        warnings.Add("存在应到但未到且尚未填写缺席原因的人员，建议补充缺席原因（已开展时缺席原因必填）。");
                        break;
                    }
                }
            }

            // ---------------- 软提示（可确认后保存） ----------------
            if (Clean(a.Location).Length == 0) warnings.Add("活动地点为空，建议填写。");
            if (Clean(a.HostName).Length == 0) warnings.Add("主持人为空，建议填写。");
            if (Clean(a.RecorderName).Length == 0) warnings.Add("记录人为空，建议填写。");
            if (status == ActivityStatus.Cancelled && Clean(a.Remark).Length == 0)
                warnings.Add("活动已取消，但未填写取消原因（备注），建议补充。");
            if (typeCode == ActivityTypes.GroupMeeting && Clean(a.GroupName).Length == 0)
                warnings.Add("这是党小组会议，尚未填写党小组名称，建议补充。");
            if (typeCode == ActivityTypes.PartyLecture && Clean(a.TeacherName).Length == 0)
                warnings.Add("这是党课，尚未填写授课人，建议补充。");

            bool hasNotCounted = false;
            for (int i = 0; i < attendees.Count; i++)
            {
                ActivityAttendee at = attendees[i];
                if (at != null && !at.ShouldAttend) { hasNotCounted = true; break; }
            }
            if (hasNotCounted && Clean(a.ExpectedAdjustNote).Length == 0)
                warnings.Add("存在「不计应到」的参会人员，但未填写「应到基数调整说明」，建议补充说明。");

            return errors.Count == 0;
        }

        private static void NormalizeActivity(Activity a)
        {
            a.TypeCode = Clean(a.TypeCode);
            a.TypeName = Clean(a.TypeName);
            a.Title = Clean(a.Title);
            a.Status = Clean(a.Status);
            if (a.Status.Length == 0) a.Status = ActivityStatus.Plan;
            a.GroupName = Clean(a.GroupName);
            a.Location = Clean(a.Location);
            a.HostName = Clean(a.HostName);
            a.RecorderName = Clean(a.RecorderName);
            a.TeacherName = Clean(a.TeacherName);
            a.LectureForm = Clean(a.LectureForm);
            a.GuestsText = Clean(a.GuestsText);
            a.ExpectedAdjustNote = Clean(a.ExpectedAdjustNote);
            a.Topics = Clean(a.Topics);
            a.Content = Clean(a.Content);
            a.Decision = Clean(a.Decision);
            a.DutyAndDeadline = Clean(a.DutyAndDeadline);
            a.ImplementationNote = Clean(a.ImplementationNote);
            a.Remark = Clean(a.Remark);

            List<ActivityAttendee> attendees = new List<ActivityAttendee>();
            if (a.Attendees != null)
            {
                for (int i = 0; i < a.Attendees.Count; i++)
                {
                    ActivityAttendee at = a.Attendees[i];
                    if (at == null) continue;
                    at.MemberName = Clean(at.MemberName);
                    at.AbsenceReason = Clean(at.AbsenceReason);
                    at.SortOrder = attendees.Count;
                    attendees.Add(at);
                }
            }
            a.Attendees = attendees;

            List<DemocraticReview> reviews = new List<DemocraticReview>();
            if (a.Reviews != null)
            {
                for (int i = 0; i < a.Reviews.Count; i++)
                {
                    DemocraticReview r = a.Reviews[i];
                    if (r == null) continue;
                    r.Grade = Clean(r.Grade);
                    r.Opinion = Clean(r.Opinion);
                    r.Remark = Clean(r.Remark);
                    reviews.Add(r);
                }
            }
            a.Reviews = reviews;
        }

        /// <summary>
        /// 类型名称快照规则：新建 / 更换类型 → 取当前字典 TypeName（支委会固定「支部委员会会议」）；
        /// 同类型编辑 → 保留历史快照原名（不随类型改名而改写历史）。
        /// </summary>
        private void ResolveTypeNameForSave(Activity a)
        {
            string code = Clean(a.TypeCode);
            ActivityTypeDict type = _typeRepo.GetByCode(code);
            Activity old = a.Id > 0 ? _activityRepo.GetById(a.Id) : null;
            if (old != null && Clean(old.TypeCode) == code)
            {
                a.TypeName = Clean(old.TypeName);
                if (a.TypeName.Length == 0 && type != null)
                    a.TypeName = code == ActivityTypes.BranchCommittee ? CommitteeTypeName : (type.TypeName ?? "");
            }
            else if (type != null)
            {
                a.TypeName = code == ActivityTypes.BranchCommittee ? CommitteeTypeName : (type.TypeName ?? "");
            }
            else
            {
                a.TypeName = Clean(a.TypeName);
            }
        }

        // ================================================================== 保存 / 删除

        /// <summary>
        /// 保存活动（Id&lt;=0 新增，Id&gt;0 编辑）：单事务保存主表 + 出席人员 + 民主评议（整组同步）。
        /// 硬校验失败抛 BusinessException；软提示不阻断（由 UI 预先提示用户确认）。返回活动 Id 并回填 a.Id。
        /// </summary>
        public long SaveActivity(Activity a)
        {
            if (a == null) throw new BusinessException("活动数据不能为空。");
            NormalizeActivity(a);
            ResolveTypeNameForSave(a);

            List<string> errors, warnings;
            if (!Validate(a, out errors, out warnings))
                throw new BusinessException("活动信息未通过校验，未保存：\r\n" + string.Join("\r\n", errors.ToArray()));

            string now = DateHelper.NowStamp();
            a.UpdatedAt = now;
            if (a.Id <= 0)
            {
                a.Id = 0;
                a.CreatedAt = string.IsNullOrEmpty(a.CreatedAt) ? now : a.CreatedAt;
                int newId = _activityRepo.Insert(a);
                a.Id = newId;
                Logger.Info("新增活动 Id=" + newId + "，类型=" + a.TypeCode + "，标题=" + a.Title + "，状态=" + a.Status +
                            "，出席 " + a.Attendees.Count + " 行，评议 " + a.Reviews.Count + " 条");
                return newId;
            }

            if (_activityRepo.GetById(a.Id) == null)
                throw new BusinessException("要编辑的活动不存在或已被删除，请刷新后重试。");
            _activityRepo.UpdateWithChildren(a, true, true);
            Logger.Info("修改活动 Id=" + a.Id + "，类型=" + a.TypeCode + "，标题=" + a.Title + "，状态=" + a.Status +
                        "，出席 " + a.Attendees.Count + " 行，评议 " + a.Reviews.Count + " 条");
            return a.Id;
        }

        /// <summary>SaveActivity 的别名。</summary>
        public long Save(Activity a)
        {
            return SaveActivity(a);
        }

        /// <summary>
        /// 删除活动：单事务内先显式解除关联经费收支（FundTransaction.ActivityId=NULL），再删活动（级联删出席/评议）。
        /// 绝不删除任何收支流水；活动不存在抛 BusinessException。
        /// </summary>
        public void DeleteActivity(long id)
        {
            if (id <= 0) throw new BusinessException("要删除的活动不存在或已被删除。");
            Activity a = _activityRepo.GetById(id);
            if (a == null) throw new BusinessException("该活动不存在或已被删除，请刷新后重试。");
            string now = DateHelper.NowStamp();
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                using (SQLiteCommand cmd = new SQLiteCommand("UPDATE FundTransaction SET ActivityId=NULL, UpdatedAt=@now WHERE ActivityId=@id;", conn, tx))
                {
                    cmd.Param("@now", now);
                    cmd.Param("@id", id);
                    cmd.ExecuteNonQuery();
                }
                _activityRepo.Delete(conn, tx, id);
            });
            Logger.Info("删除活动 Id=" + id + "，标题=" + a.Title + "（关联经费收支仅解除关联，未删除任何流水）");
        }

        /// <summary>删除活动前的二次确认文案：告知关联收支笔数 / 支出合计，明确“不会被删除，仅解除关联”。</summary>
        public string GetDeleteActivityConfirmMessage(long id)
        {
            Activity a = id > 0 ? _activityRepo.GetById(id) : null;
            if (a == null) return "该活动不存在或已被删除，请刷新后重试。";
            ActivityFundSummary fund = new FundService(_db).GetActivityFundSummary(id);
            StringBuilder sb = new StringBuilder();
            sb.Append("确认删除活动「").Append(a.Title).Append("」吗？\r\n\r\n");
            sb.Append("删除后将同时删除该活动的出席人员与民主评议记录，且不可在软件内撤销。\r\n");
            if (fund.Count > 0)
            {
                sb.Append("该活动关联 ").Append(fund.Count).Append(" 笔经费收支（其中支出合计 ")
                  .Append(MoneyHelper.FormatMoney2(fund.ExpenseTotal)).Append(" 元）。删除活动后，这些收支记录不会被删除，仅解除关联。\r\n");
            }
            else
            {
                sb.Append("该活动当前未关联经费收支。\r\n");
            }
            sb.Append("日常备份请使用『设置与备份』中的手动备份功能。");
            return sb.ToString();
        }

        /// <summary>读取活动详情（挂 Attendees 与 Reviews）；不存在返回 null。</summary>
        public Activity GetActivity(long id)
        {
            if (id <= 0) return null;
            return _activityRepo.GetById(id);
        }

        // ================================================================== 复制为计划

        /// <summary>
        /// 复制活动为新的「计划中」草稿（未保存，Id=0）：保留类型/扩大会/主持人/记录人/地点/责任分工与完成时限/议题等，
        /// Content、Decision、ImplementationNote 清空；出席人员按原名单深拷贝（保留应到/实到）；评议记录清空。
        /// </summary>
        public Activity CopyAsPlan(long id)
        {
            Activity a = id > 0 ? _activityRepo.GetById(id) : null;
            if (a == null) throw new BusinessException("要复制的活动不存在或已被删除，请刷新后重试。");
            return CopyAsPlan(a);
        }

        public Activity CopyAsPlan(Activity source)
        {
            if (source == null) throw new ArgumentNullException("source");
            Activity copy = new Activity();
            copy.Id = 0;
            copy.TypeCode = source.TypeCode;
            copy.TypeName = source.TypeName;
            copy.Title = source.Title;
            copy.Status = ActivityStatus.Plan;
            copy.IsExpanded = source.IsExpanded;
            copy.GroupName = source.GroupName;
            copy.StartTime = source.StartTime;
            copy.EndTime = source.EndTime;
            copy.Location = source.Location;
            copy.HostName = source.HostName;
            copy.RecorderName = source.RecorderName;
            copy.TeacherName = source.TeacherName;
            copy.LectureForm = source.LectureForm;
            copy.GuestsText = source.GuestsText;
            copy.ExpectedAdjustNote = source.ExpectedAdjustNote;
            copy.CountAsOrgLife = source.CountAsOrgLife;
            copy.Topics = source.Topics;
            copy.DutyAndDeadline = source.DutyAndDeadline;
            copy.Remark = source.Remark;
            copy.Content = "";
            copy.Decision = "";
            copy.ImplementationNote = "";
            copy.CreatedAt = "";
            copy.UpdatedAt = "";

            copy.Attendees = new List<ActivityAttendee>();
            if (source.Attendees != null)
            {
                for (int i = 0; i < source.Attendees.Count; i++)
                {
                    ActivityAttendee at = source.Attendees[i];
                    if (at == null) continue;
                    ActivityAttendee row = new ActivityAttendee();
                    row.Id = 0;
                    row.ActivityId = 0;
                    row.MemberId = at.MemberId;
                    row.MemberName = at.MemberName ?? "";
                    row.ShouldAttend = at.ShouldAttend;
                    row.IsPresent = at.IsPresent;
                    row.AbsenceReason = at.AbsenceReason ?? "";
                    row.SortOrder = copy.Attendees.Count;
                    row.CreatedAt = "";
                    copy.Attendees.Add(row);
                }
            }
            copy.Reviews = new List<DemocraticReview>();
            return copy;
        }

        // ================================================================== 查询

        /// <summary>活动列表（委托 ActivityRepo.GetAllFiltered）。typeFilter 为空 + excludeCommitteeDefault=true → 不含支委会；"ALL_INCLUDE_COMMITTEE" → 含支委会全部。</summary>
        public List<Activity> GetActivities(DateTime? from = null, DateTime? to = null, string typeFilter = "", string status = "",
            string keyword = "", bool excludeCommitteeDefault = true)
        {
            return _activityRepo.GetAllFiltered(from, to, typeFilter, status, keyword, excludeCommitteeDefault) ?? new List<Activity>();
        }

        /// <summary>支委会会议列表（TypeCode 固定 BranchCommittee，按开始时间倒序）。</summary>
        public List<Activity> GetCommitteeMeetings(DateTime? from = null, DateTime? to = null, string keyword = "")
        {
            return _activityRepo.GetCommitteeMeetings(from, to, keyword) ?? new List<Activity>();
        }

        /// <summary>已开展且计入组织生活考勤的全部活动（供未参会统计内存扫描）。</summary>
        public List<Activity> GetDoneOrgLifeActivities()
        {
            return _activityRepo.GetDoneOrgLifeAll() ?? new List<Activity>();
        }

        /// <summary>某党员出现在参会子表中的活动列表（按时间倒序）。</summary>
        public List<Activity> GetByMemberAttendance(long memberId)
        {
            if (memberId <= 0) return new List<Activity>();
            return _activityRepo.GetByMemberAttendance(memberId) ?? new List<Activity>();
        }

        public List<Activity> GetForExport(IEnumerable<long> ids)
        {
            return ids == null ? new List<Activity>() : (_activityRepo.GetForWordExport(ids.ToList()) ?? new List<Activity>());
        }

        public List<Activity> GetForExport(IEnumerable<int> ids)
        {
            return ids == null ? new List<Activity>() : (_activityRepo.GetForWordExport(ids.ToList()) ?? new List<Activity>());
        }

        /// <summary>活动关联的经费收支汇总（笔数、收支合计、明细）；委托 FundService，不修改流水。</summary>
        public ActivityFundSummary GetActivityFundSummary(long activityId)
        {
            return new FundService(_db).GetActivityFundSummary(activityId);
        }

        // ================================================================== 默认在册党员带入

        /// <summary>
        /// 默认带入在册党员（LeaveBranchDate 为空）：读取库中在册党员，追加到 draft.Attendees。
        /// 已在名单中的 MemberId 跳过、不覆盖已有 ShouldAttend / IsPresent / AbsenceReason；返回新增人数。
        /// </summary>
        public int BuildDefaultAttendees(Activity draft)
        {
            if (draft == null) throw new ArgumentNullException("draft");
            List<Member> onRoster = _memberRepo.GetAllForPick(false) ?? new List<Member>();
            return BuildDefaultAttendees(draft, onRoster);
        }

        /// <summary>纯内存版：从候选党员中筛出在册（IsOnRoster）者按姓名排序，追加未在名单中的党员并返回新增人数。</summary>
        public static int BuildDefaultAttendees(Activity draft, IEnumerable<Member> onRosterMembers)
        {
            if (draft == null) throw new ArgumentNullException("draft");
            if (draft.Attendees == null) draft.Attendees = new List<ActivityAttendee>();
            int added = 0;
            if (onRosterMembers == null) return 0;

            HashSet<long> existing = new HashSet<long>();
            for (int i = 0; i < draft.Attendees.Count; i++)
                if (draft.Attendees[i] != null && draft.Attendees[i].MemberId.HasValue) existing.Add(draft.Attendees[i].MemberId.Value);
            int next = draft.Attendees.Where(x => x != null).Select(x => x.SortOrder).DefaultIfEmpty(-1).Max() + 1;

            List<Member> ordered = onRosterMembers
                .Where(m => m != null && m.IsOnRoster)
                .OrderBy(m => (m.Name ?? ""), StringComparer.Ordinal)
                .ThenBy(m => m.Id)
                .ToList();
            for (int i = 0; i < ordered.Count; i++)
            {
                Member m = ordered[i];
                if (existing.Contains(m.Id)) continue;
                ActivityAttendee row = new ActivityAttendee();
                row.MemberId = m.Id;
                row.MemberName = m.Name ?? "";
                row.ShouldAttend = true;
                row.IsPresent = true;
                row.AbsenceReason = null;
                row.SortOrder = next++;
                row.CreatedAt = "";
                draft.Attendees.Add(row);
                existing.Add(m.Id);
                added++;
            }
            return added;
        }

        // ================================================================== 支委名单带入

        /// <summary>读取设置中的支委委员名单（BranchCommitteeMembers）并解析为姓名列表（去重保序）。</summary>
        public List<string> GetCommitteeMemberNames()
        {
            return CommitteeMemberNamesHelper.Parse(_settings.GetString(AppSettingKeys.BranchCommitteeMembers, ""));
        }

        /// <summary>按设置中的支委名单从库中全部党员里匹配带入（不覆盖已勾选行）。</summary>
        public CommitteeBuildResult BuildCommitteeAttendees(Activity draft)
        {
            if (draft == null) throw new ArgumentNullException("draft");
            List<Member> all = _memberRepo.GetAllForPick(true) ?? new List<Member>();
            return BuildCommitteeAttendees(draft, all);
        }

        /// <summary>按设置中的支委名单从传入党员列表中匹配带入。</summary>
        public CommitteeBuildResult BuildCommitteeAttendees(Activity draft, List<Member> allMembers)
        {
            if (draft == null) throw new ArgumentNullException("draft");
            return BuildCommitteeAttendees(draft, (IEnumerable<Member>)allMembers, GetCommitteeMemberNames());
        }

        /// <summary>
        /// 纯内存版：按名单顺序逐名匹配在册党员（姓名精确匹配）。
        /// 唯一匹配且尚未在名单中 → 新增参会有行（应到、实到）；已在名单中 → SkippedExisting++（不覆盖已勾选）；
        /// 无匹配 → MissingNames；多名同名在册党员 → AmbiguousNames（不猜测、不带入）。
        /// </summary>
        public static CommitteeBuildResult BuildCommitteeAttendees(Activity draft, IEnumerable<Member> allMembers, IEnumerable<string> names)
        {
            if (draft == null) throw new ArgumentNullException("draft");
            CommitteeBuildResult result = new CommitteeBuildResult();
            if (draft.Attendees == null) draft.Attendees = new List<ActivityAttendee>();

            List<string> nameList = new List<string>();
            if (names != null)
            {
                HashSet<string> seenNames = new HashSet<string>(StringComparer.Ordinal);
                foreach (string n in names)
                {
                    string s = Clean(n);
                    if (s.Length > 0 && seenNames.Add(s)) nameList.Add(s);
                }
            }
            if (nameList.Count == 0) return result;

            List<Member> members = new List<Member>();
            if (allMembers != null) foreach (Member m in allMembers) if (m != null) members.Add(m);

            HashSet<long> existing = new HashSet<long>();
            for (int i = 0; i < draft.Attendees.Count; i++)
                if (draft.Attendees[i] != null && draft.Attendees[i].MemberId.HasValue) existing.Add(draft.Attendees[i].MemberId.Value);
            int next = draft.Attendees.Where(x => x != null).Select(x => x.SortOrder).DefaultIfEmpty(-1).Max() + 1;

            for (int i = 0; i < nameList.Count; i++)
            {
                string name = nameList[i];
                List<Member> candidates = members.Where(m => m.IsOnRoster && string.Equals(Clean(m.Name), name, StringComparison.Ordinal)).ToList();
                if (candidates.Count == 0)
                {
                    result.MissingNames.Add(name);
                    continue;
                }
                if (candidates.Count > 1)
                {
                    result.AmbiguousNames.Add(name);
                    continue;
                }
                Member match = candidates[0];
                if (existing.Contains(match.Id))
                {
                    result.SkippedExisting++;
                    continue;
                }
                ActivityAttendee row = new ActivityAttendee();
                row.MemberId = match.Id;
                row.MemberName = match.Name ?? name;
                row.ShouldAttend = true;
                row.IsPresent = true;
                row.AbsenceReason = "";
                row.SortOrder = next++;
                row.CreatedAt = "";
                draft.Attendees.Add(row);
                existing.Add(match.Id);
                result.AddedNames.Add(name);
            }
            return result;
        }

        /// <summary>支委名单带入结果提示文案：名单为空给出设置引导；有缺失 / 重名时按规格追加提示。</summary>
        public string FormatCommitteeBuildMessage(CommitteeBuildResult r)
        {
            if (r == null) return "";
            int added = r.AddedNames == null ? 0 : r.AddedNames.Count;
            int missing = r.MissingNames == null ? 0 : r.MissingNames.Count;
            int ambiguous = r.AmbiguousNames == null ? 0 : r.AmbiguousNames.Count;
            if (added == 0 && missing == 0 && ambiguous == 0 && r.SkippedExisting == 0)
                return "未在设置中维护支委委员名单，可改为手动勾选『带入在册党员』或在设置页填写名单";

            StringBuilder sb = new StringBuilder();
            sb.Append("已按支委名单带入 ").Append(added).Append(" 人（跳过已在名单中 ").Append(r.SkippedExisting).Append(" 人）。");
            if (missing > 0)
                sb.Append("\r\n以下姓名未在未转出党员档案中找到，请核对姓名或先建档（未自动计入应到）：")
                  .Append(string.Join("、", r.MissingNames.ToArray()));
            if (ambiguous > 0)
                sb.Append("\r\n以下姓名存在多名同名未转出党员，为避免带错人未自动带入，请在出席名单手动添加对应行：")
                  .Append(string.Join("、", r.AmbiguousNames.ToArray()));
            return sb.ToString();
        }

        // ================================================================== 统计

        /// <summary>
        /// 组织生活统计（按开始时间年份）：仅统计 Status=Done 且 CountAsOrgLife=true 的活动；
        /// 应到 = Σ ExpectedCount（MemberId 非空且 ShouldAttend），实到 = Σ ActualCount（MemberId 非空且 IsPresent），
        /// 缺席 = Σ AbsentCount；出席率 = 实到 / 应到（应到为 0 时为 0）。只统计人数，不做任何法定人数判断。
        /// </summary>
        public OrgLifeStats GetOrgLifeStats(int year)
        {
            List<Activity> all = _activityRepo.GetDoneOrgLifeAll() ?? new List<Activity>();
            OrgLifeStats stats = new OrgLifeStats();
            stats.Year = year;
            for (int i = 0; i < all.Count; i++)
            {
                Activity a = all[i];
                if (a == null || a.StartTime.Year != year) continue;
                stats.ActivityCount++;
                stats.ExpectedCount += a.ExpectedCount;
                stats.ActualCount += a.ActualCount;
                stats.AbsentCount += a.AbsentCount;
            }
            stats.AttendanceRate = stats.ExpectedCount > 0 ? (decimal)stats.ActualCount / stats.ExpectedCount : 0m;
            return stats;
        }

        /// <summary>
        /// 支委会会议统计：TotalCount 含已取消；RecordedCount = 未取消（计划中 + 已开展）；ExpandedCount = 未取消且扩大会；
        /// Expected/Actual/Absent 为未取消记录的出席人数之和；LatestMeetingDate = 未取消记录的最大开始时间。
        /// </summary>
        public CommitteeStats GetCommitteeStats(DateTime? from = null, DateTime? to = null)
        {
            List<Activity> list = _activityRepo.GetCommitteeMeetings(from, to, null) ?? new List<Activity>();
            CommitteeStats s = new CommitteeStats();
            s.From = from;
            s.To = to;
            for (int i = 0; i < list.Count; i++)
            {
                Activity a = list[i];
                if (a == null) continue;
                s.TotalCount++;
                if (a.Status == ActivityStatus.Cancelled) { s.CancelledCount++; continue; }
                s.RecordedCount++;
                if (a.Status == ActivityStatus.Done) s.DoneCount++;
                else s.PlanCount++;
                if (a.IsExpanded) s.ExpandedCount++;
                s.ExpectedTotal += a.ExpectedCount;
                s.ActualTotal += a.ActualCount;
                s.AbsentTotal += a.AbsentCount;
                if (!s.LatestMeetingDate.HasValue || a.StartTime > s.LatestMeetingDate.Value) s.LatestMeetingDate = a.StartTime;
            }
            return s;
        }

        /// <summary>
        /// 首页概况（按开始时间年份，缺省今年）：活动总数/计划中/已开展/已取消、计入组织生活的已开展活动数、
        /// 支委会记录数（未取消 = 计划中 + 已开展）、支委会已开展 / 计划中 / 已取消 / 全部计数、最近一次未取消支委会的会议时间。
        /// </summary>
        public ActivityOverview GetActivityOverview(int? year = null)
        {
            int y = year ?? DateTime.Today.Year;
            List<Activity> all = _activityRepo.GetAllFiltered(null, null, AllIncludeCommittee, null, null, false) ?? new List<Activity>();
            ActivityOverview o = new ActivityOverview();
            o.Year = y;
            for (int i = 0; i < all.Count; i++)
            {
                Activity a = all[i];
                if (a == null || a.StartTime.Year != y) continue;
                bool committee = Clean(a.TypeCode) == ActivityTypes.BranchCommittee;
                o.TotalCount++;
                if (a.Status == ActivityStatus.Done) o.DoneCount++;
                else if (a.Status == ActivityStatus.Cancelled) o.CancelledCount++;
                else o.PlannedCount++;
                if (a.Status == ActivityStatus.Done && a.CountAsOrgLife) o.OrgLifeDoneCount++;

                if (committee)
                {
                    o.CommitteeTotalCount++;
                    if (a.Status == ActivityStatus.Cancelled)
                    {
                        o.CommitteeCancelledCount++;
                        continue;
                    }
                    o.CommitteeRecordedCount++;
                    if (a.Status == ActivityStatus.Done) o.CommitteeDoneCount++;
                    else o.CommitteePlanCount++;
                    if (!o.LatestCommitteeStartTime.HasValue || a.StartTime > o.LatestCommitteeStartTime.Value)
                        o.LatestCommitteeStartTime = a.StartTime;
                }
            }
            o.LatestCommitteeDate = o.LatestCommitteeStartTime;
            return o;
        }
    }
}
