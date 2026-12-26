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
    /// 党员档案服务：精简字段校验、身份证查重、在册/已转出、普通删除（单事务级联清理四张子表）。
    /// 所有写操作均做业务校验并以 BusinessException 抛出可直接展示给用户的消息。
    /// </summary>
    public class MemberService
    {
        private readonly DbContext _db;
        private readonly MemberRepo _repo;
        private readonly DuesRecordRepo _duesRepo;

        public MemberService(DbContext db)
            : this(db ?? new DbContext(), null)
        {
        }

        public MemberService(DbContext db, MemberRepo repo)
        {
            _db = db ?? new DbContext();
            _repo = repo ?? new MemberRepo(_db);
            _duesRepo = new DuesRecordRepo(_db);
        }

        // ------------------------------------------------------------------
        // 查询
        // ------------------------------------------------------------------

        /// <summary>列表查询。rosterFilter：All / OnRoster（未转出）/ Transferred（已转出）；keyword 匹配姓名、身份证号、联系电话、工作单位。</summary>
        public List<Member> GetAll(string keyword = null, string rosterFilter = "All")
        {
            List<Member> list = _repo.GetAll((keyword ?? "").Trim(), NormalizeRosterFilter(rosterFilter));
            return list ?? new List<Member>();
        }

        /// <summary>与 GetAll 等价的语义化别名，供搜索框使用。</summary>
        public List<Member> Search(string keyword, string rosterFilter = "All")
        {
            return GetAll(keyword, rosterFilter);
        }

        /// <summary>按在册口径取党员名册（默认仅未转出）；keyword 可空。</summary>
        public List<Member> GetRoster(string keyword = null, bool includeTransferred = false)
        {
            return GetAll(keyword, includeTransferred ? "All" : "OnRoster");
        }

        /// <summary>下拉选择用的精简党员列表（含是否在册标记）。</summary>
        public List<Member> GetForPick(bool includeTransferred = false)
        {
            List<Member> list = _repo.GetAllForPick(includeTransferred);
            return list ?? new List<Member>();
        }

        public Member GetById(long id)
        {
            if (id <= 0) return null;
            return _repo.GetById(id);
        }

        /// <summary>按身份证号查党员（先 IdCardHelper.Normalize：去空白、x 转大写）。</summary>
        public Member GetByIdCard(string idCard)
        {
            string normalized = IdCardHelper.Normalize(idCard);
            if (normalized.Length == 0) return null;
            return _repo.GetByIdCard(normalized);
        }

        public Member FindByIdCard(string idCard)
        {
            return GetByIdCard(idCard);
        }

        /// <summary>身份证号是否已存在（可排除指定党员自身 Id）。</summary>
        public bool IdCardExists(string idCard, long excludeId = 0)
        {
            return FindNameByIdCard(idCard, excludeId) != null;
        }

        /// <summary>查重：已存在返回库中该党员的姓名（可能为空串），不存在返回 null。</summary>
        public string FindNameByIdCard(string idCard, long excludeId = 0)
        {
            string normalized = IdCardHelper.Normalize(idCard);
            if (normalized.Length == 0) return null;
            return _repo.FindNameByIdCard(normalized, excludeId);
        }

        /// <summary>按姓名精确匹配（供支委名单一键带入：仅未转出 + 统计同名人数）。</summary>
        public List<Member> GetByNameExact(string name, bool onlyOnRoster)
        {
            List<Member> list = _repo.GetByNameExact((name ?? "").Trim(), onlyOnRoster);
            return list ?? new List<Member>();
        }

        // ------------------------------------------------------------------
        // 校验与规范化
        // ------------------------------------------------------------------

        /// <summary>
        /// 校验党员档案（不修改 m）。errors 非空即阻断保存；warnings 仅提示不阻断。
        /// 必填：姓名、身份证号；身份证号查重（去空白、x 统一大写后精确比较）。
        /// </summary>
        public void Validate(Member m, out List<string> errors, out List<string> warnings)
        {
            ValidateCore(m, true, out errors, out warnings);
        }

        private void ValidateCore(Member m, bool checkDuplicate, out List<string> errors, out List<string> warnings)
        {
            errors = new List<string>();
            warnings = new List<string>();
            if (m == null)
            {
                errors.Add("党员信息不能为空。");
                return;
            }

            // 姓名：必填、去首尾空白后判断、不超过 50 字符
            string name = (m.Name ?? "").Trim();
            if (name.Length == 0) errors.Add("姓名不能为空。");
            else if (name.Length > 50) errors.Add("姓名长度不能超过 50 个字符。");

            // 身份证号：必填；去所有空白 + x 转大写（IdCardHelper.Normalize）后查重
            string id = IdCardHelper.Normalize(m.IdCard);
            if (id.Length == 0)
            {
                errors.Add("身份证号不能为空。");
            }
            else
            {
                if (!IdCardHelper.LengthLooksNormal(id))
                {
                    warnings.Add(string.Format(CultureInfo.InvariantCulture,
                        "身份证号长度异常（{0} 位），请核对是否输错", id.Length));
                }
                long excludeId = m.Id > 0 ? m.Id : 0L;
                string existing = _repo.FindNameByIdCard(id, excludeId);
                if (existing != null && checkDuplicate)
                {
                    errors.Add("该身份证号已存在于党员档案中（" + existing + "），请勿重复建档。");
                }
            }

            // 联系电话：选填，不校验格式；纯数字且位数过短时仅给非阻断提示
            string phone = (m.Phone ?? "").Trim();
            if (phone.Length > 0)
            {
                bool allDigits = true;
                for (int i = 0; i < phone.Length; i++)
                {
                    if (phone[i] < '0' || phone[i] > '9') { allDigits = false; break; }
                }
                if (allDigits && phone.Length < 7)
                {
                    warnings.Add(string.Format(CultureInfo.InvariantCulture,
                        "联系电话长度异常（{0} 位），请核对是否输错", phone.Length));
                }
            }

            // 日期：DateTime? 类型本身即合法日期；进入/转出顺序异常仅提示
            if (m.LeaveBranchDate.HasValue && m.JoinBranchDate.HasValue &&
                m.LeaveBranchDate.Value.Date < m.JoinBranchDate.Value.Date)
            {
                warnings.Add("转出本支部日期早于进入本支部日期，请核对");
            }

            // 备注、工作单位、行政职务、单位地址：选填、无格式限制
        }

        /// <summary>导入用校验：返回硬错误列表；existingName 返回库中同身份证的既有党员姓名（无则 null）。
        /// allowExistingIdCard=true 时（导入更新已有党员）不把「身份证已存在」当错误。</summary>
        public List<string> ValidateForImport(Member m, bool allowExistingIdCard, out string existingName)
        {
            List<string> warnings;
            return ValidateForImport(m, allowExistingIdCard, out existingName, out warnings);
        }

        public List<string> ValidateForImport(Member m, bool allowExistingIdCard, out string existingName, out List<string> warnings)
        {
            existingName = null;
            if (m != null)
            {
                string id = IdCardHelper.Normalize(m.IdCard);
                if (id.Length > 0)
                {
                    long exclude = m.Id > 0 ? m.Id : 0L;
                    existingName = _repo.FindNameByIdCard(id, exclude);
                }
            }
            List<string> errors;
            ValidateCore(m, !allowExistingIdCard, out errors, out warnings);
            return errors;
        }

        /// <summary>就地规范化：姓名/各文本 Trim、null→""、身份证号去空白并大写 x（与校验口径一致）。</summary>
        public static void NormalizeMember(Member m)
        {
            if (m == null) return;
            m.Name = (m.Name ?? "").Trim();
            m.IdCard = IdCardHelper.Normalize(m.IdCard);
            m.Phone = (m.Phone ?? "").Trim();
            m.WorkUnit = (m.WorkUnit ?? "").Trim();
            m.AdminDuty = (m.AdminDuty ?? "").Trim();
            m.WorkUnitAddress = (m.WorkUnitAddress ?? "").Trim();
            m.Remark = (m.Remark ?? "").Trim();
        }

        /// <summary>实例版规范化（等价于 NormalizeMember）。</summary>
        public void Normalize(Member m)
        {
            NormalizeMember(m);
        }

        // ------------------------------------------------------------------
        // 写：新增 / 修改 / 保存 / 删除
        // ------------------------------------------------------------------

        /// <summary>新增党员档案，返回新 Id。校验失败抛 BusinessException（消息含全部错误）。</summary>
        public long Insert(Member m)
        {
            List<string> errors, warnings;
            Validate(m, out errors, out warnings);
            if (errors.Count > 0) throw new BusinessException(JoinErrors(errors));

            NormalizeMember(m);
            string now = DateHelper.NowStamp();
            m.CreatedAt = now;
            m.UpdatedAt = now;

            int id;
            try
            {
                id = _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
                {
                    return _repo.Insert(conn, tx, m);
                });
            }
            catch (SQLiteException ex)
            {
                if (IsIdCardUniqueViolation(ex)) throw new BusinessException(BuildDuplicateMessage(m));
                throw;
            }
            if (id > 0) m.Id = id;
            Logger.Info("新增党员档案：Id=" + m.Id.ToString(CultureInfo.InvariantCulture) + "，姓名=" + m.Name);
            return m.Id;
        }

        /// <summary>修改党员档案（保留原 CreatedAt）。校验失败抛 BusinessException。</summary>
        public void Update(Member m)
        {
            if (m == null) throw new BusinessException("党员信息不能为空。");
            if (m.Id <= 0) throw new BusinessException("缺少党员档案编号，无法保存。");
            Member existing = _repo.GetById(m.Id);
            if (existing == null) throw new BusinessException("该党员档案不存在，可能已被删除，无法保存。");

            List<string> errors, warnings;
            Validate(m, out errors, out warnings);
            if (errors.Count > 0) throw new BusinessException(JoinErrors(errors));

            NormalizeMember(m);
            m.CreatedAt = string.IsNullOrEmpty(existing.CreatedAt) ? DateHelper.NowStamp() : existing.CreatedAt;
            m.UpdatedAt = DateHelper.NowStamp();

            try
            {
                _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
                {
                    _repo.Update(conn, tx, m);
                });
            }
            catch (SQLiteException ex)
            {
                if (IsIdCardUniqueViolation(ex)) throw new BusinessException(BuildDuplicateMessage(m));
                throw;
            }
            Logger.Info("修改党员档案：Id=" + m.Id.ToString(CultureInfo.InvariantCulture) + "，姓名=" + m.Name);
        }

        /// <summary>Id≤0 走新增，否则走修改；返回党员 Id。</summary>
        public long Save(Member m)
        {
            if (m == null) throw new BusinessException("党员信息不能为空。");
            if (m.Id <= 0) return Insert(m);
            Update(m);
            return m.Id;
        }

        public long SaveMember(Member m) { return Save(m); }
        public long AddMember(Member m) { return Insert(m); }

        /// <summary>删除党员档案，返回被清理的关联子表条数。单事务级联删除 DuesRecord / ActivityAttendee / DemocraticReview / AttendanceExemption，
        /// 绝不删除 FundTransaction 或 Activity 主记录。</summary>
        public MemberLinkedCounts DeleteMember(long memberId)
        {
            Member existing = _repo.GetById(memberId);
            if (existing == null) throw new BusinessException("该党员档案不存在或已被删除。");

            MemberLinkedCounts counts = GetLinkedCounts(memberId);
            _db.ExecuteInTransaction(delegate(SQLiteConnection conn, SQLiteTransaction tx)
            {
                _repo.DeleteWithChildren(conn, tx, memberId);
            });
            Logger.Warn(string.Format(CultureInfo.InvariantCulture,
                "删除党员档案：Id={0}，姓名={1}；级联清理 DuesRecord={2} 条、ActivityAttendee={3} 条、DemocraticReview={4} 条、AttendanceExemption={5} 条（不涉及 FundTransaction）。",
                memberId, existing.Name ?? "", counts.Dues, counts.Attendees, counts.Reviews, counts.Exemptions));
            return counts;
        }

        public MemberLinkedCounts Delete(long memberId)
        {
            return DeleteMember(memberId);
        }

        /// <summary>读取党员关联子表条数（删除二次确认文案用）。</summary>
        public MemberLinkedCounts GetLinkedCounts(long memberId)
        {
            int dues, attendees, reviews, exemptions;
            _repo.GetLinkedCounts(memberId, out dues, out attendees, out reviews, out exemptions);
            return new MemberLinkedCounts { Dues = dues, Attendees = attendees, Reviews = reviews, Exemptions = exemptions };
        }

        /// <summary>删除党员二次确认文案（有 .NET 换行 \r\n）。无关联记录时用简短确认。</summary>
        public static string BuildDeleteConfirmMessage(string memberName, MemberLinkedCounts counts)
        {
            if (counts == null || counts.Total == 0)
            {
                return "确认删除党员「" + (memberName ?? "") + "」的档案吗？";
            }
            return BuildDeleteConfirmMessage(memberName, counts.Dues, counts.Attendees, counts.Reviews, counts.Exemptions);
        }

        public static string BuildDeleteConfirmMessage(string memberName, int dues, int attendees, int reviews, int exemptions)
        {
            if (dues + attendees + reviews + exemptions == 0)
            {
                return "确认删除党员「" + (memberName ?? "") + "」的档案吗？";
            }
            var sb = new StringBuilder();
            sb.Append("确认删除党员「").Append(memberName ?? "").Append("」的档案吗？").Append("\r\n\r\n");
            sb.Append("将一并删除以下关联记录（不可在软件内撤销）：").Append("\r\n");
            sb.Append("· 按月党费记录：").Append(dues.ToString(CultureInfo.InvariantCulture)).Append(" 条").Append("\r\n");
            sb.Append("· 会议出席记录：").Append(attendees.ToString(CultureInfo.InvariantCulture)).Append(" 条").Append("\r\n");
            sb.Append("· 民主评议记录：").Append(reviews.ToString(CultureInfo.InvariantCulture)).Append(" 条").Append("\r\n");
            sb.Append("· 考勤豁免设置：").Append(exemptions.ToString(CultureInfo.InvariantCulture)).Append(" 条").Append("\r\n\r\n");
            sb.Append("（已录入的支部经费收支记录不会受影响。日常备份请使用『设置与备份』中的手动备份功能。）");
            return sb.ToString();
        }

        // ------------------------------------------------------------------
        // 党员列表「本月党费」状态
        // ------------------------------------------------------------------

        /// <summary>为列表中的党员填充 CurrentMonthDuesStatus（按指定月或当前自然月的 DuesRecord："/"→Slash，已缴→Paid，未缴→Unpaid；无记录→null）。</summary>
        public void FillCurrentMonthDuesStatus(IList<Member> members, string yearMonth = null)
        {
            if (members == null || members.Count == 0) return;
            string ym = string.IsNullOrEmpty(yearMonth) ? DateHelper.ToMonthDb(DateTime.Today) : yearMonth;
            List<DuesRecord> recs = _duesRepo.GetByMonth(ym) ?? new List<DuesRecord>();
            var map = new Dictionary<long, DuesRecord>();
            foreach (DuesRecord r in recs) { if (r != null) map[r.MemberId] = r; }
            foreach (Member m in members)
            {
                if (m == null) continue;
                DuesRecord r;
                m.CurrentMonthDuesStatus = (map.TryGetValue(m.Id, out r) && r != null) ? (DuesState?)r.State : null;
            }
        }

        /// <summary>列表「本月党费」列显示文案：已缴 / 未缴 / "/" / 未录入（在册无记录）/ —（已转出且无记录）。
        /// 需先调用 FillCurrentMonthDuesStatus 或 LoadCurrentMonthDuesStatusText。</summary>
        public static string FormatCurrentMonthDuesStatus(Member member)
        {
            if (member == null) return "";
            if (!member.CurrentMonthDuesStatus.HasValue) return member.IsOnRoster ? "未录入" : "—";
            return EnumText.DuesStateText(member.CurrentMonthDuesStatus.Value);
        }

        /// <summary>按指定月（默认当前月）加载该党员当月记录并回填 CurrentMonthDuesStatus，返回显示文案。</summary>
        public string LoadCurrentMonthDuesStatusText(Member member, string yearMonth = null)
        {
            if (member == null) return "";
            string ym = string.IsNullOrEmpty(yearMonth) ? DateHelper.ToMonthDb(DateTime.Today) : yearMonth;
            DuesRecord r = _duesRepo.GetOne(member.Id, ym);
            member.CurrentMonthDuesStatus = r != null ? (DuesState?)r.State : null;
            return FormatCurrentMonthDuesStatus(member);
        }

        // ------------------------------------------------------------------
        // 内部工具
        // ------------------------------------------------------------------

        private static string NormalizeRosterFilter(string filter)
        {
            if (string.IsNullOrWhiteSpace(filter)) return "All";
            string s = filter.Trim();
            if (s.Equals("All", StringComparison.OrdinalIgnoreCase) || s == "全部" || s == "全部党员") return "All";
            if (s.Equals("OnRoster", StringComparison.OrdinalIgnoreCase) || s == "在册" || s == "在册党员" ||
                s == "在册党员(未转出)" || s == "在册党员（未转出）") return "OnRoster";
            if (s.Equals("Transferred", StringComparison.OrdinalIgnoreCase) || s == "已转出" || s == "已转出党员") return "Transferred";
            return "All";
        }

        internal static string JoinErrors(IList<string> errors)
        {
            if (errors == null || errors.Count == 0) return "";
            if (errors.Count == 1) return errors[0];
            var sb = new StringBuilder();
            sb.Append("请修正以下问题后再保存：").Append("\r\n");
            foreach (string e in errors) sb.Append("· ").Append(e).Append("\r\n");
            return sb.ToString().TrimEnd('\r', '\n');
        }

        private static bool IsIdCardUniqueViolation(SQLiteException ex)
        {
            string msg = ex == null ? "" : (ex.Message ?? "");
            return msg.IndexOf("UNIQUE", StringComparison.OrdinalIgnoreCase) >= 0 &&
                   msg.IndexOf("IdCard", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private string BuildDuplicateMessage(Member m)
        {
            string normalized = IdCardHelper.Normalize(m == null ? null : m.IdCard);
            string existing = null;
            if (normalized.Length > 0)
            {
                // 走到这里说明唯一索引冲突，按全库查重拿到既有党员姓名用于提示
                existing = FindNameByIdCard(normalized, 0);
            }
            return "该身份证号已存在于党员档案中（" + (existing ?? "其他党员") + "），请勿重复建档。";
        }
    }
}
