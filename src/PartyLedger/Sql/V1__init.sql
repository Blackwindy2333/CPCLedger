-- ============================================================================
-- PartyLedger V2.0 V1 初始化脚本（共 10 张表）
-- 由 DatabaseInitializer 在一个事务内执行，完成后设置 PRAGMA user_version = 1。
-- 严禁在本脚本中加入任何旧版已删除表（OrgTransfer / PartyGroup / DuesBaseHistory /
-- DuesMonth / DuesPayment / DuesAllocation / DuesRemit / ActivityAttachment）。
-- ============================================================================

-- ---------- 1. 党员精简档案（D05：仅 10 个业务字段） ----------
CREATE TABLE Member (
    Id              INTEGER PRIMARY KEY AUTOINCREMENT,
    Name            TEXT    NOT NULL,             -- 姓名（必填）
    IdCard          TEXT    NOT NULL,             -- 身份证号（必填，全库唯一，统一去空格大写存）
    Phone           TEXT,                         -- 联系电话
    WorkUnit        TEXT,                         -- 工作单位
    AdminDuty       TEXT,                         -- 行政职务
    WorkUnitAddress TEXT,                         -- 单位地址
    JoinDate        TEXT,                         -- 入党时间 yyyy-MM-dd（可空，填了须合法日期）
    JoinBranchDate  TEXT,                         -- 进入本支部日期 yyyy-MM-dd（可空）
    LeaveBranchDate TEXT,                         -- 转出本支部日期 yyyy-MM-dd（空=在册，非空=已转出）
    Remark          TEXT,                         -- 备注
    CreatedAt       TEXT    NOT NULL,
    UpdatedAt       TEXT    NOT NULL
);
CREATE UNIQUE INDEX UX_Member_IdCard         ON Member(IdCard);
CREATE INDEX        IX_Member_Name           ON Member(Name);
CREATE INDEX        IX_Member_LeaveBranchDate ON Member(LeaveBranchDate);

-- ---------- 2. 按月党费登记表（D13-新：仅金额、是否缴纳、“/”空缺） ----------
CREATE TABLE DuesRecord (
    Id         INTEGER PRIMARY KEY AUTOINCREMENT,
    MemberId   INTEGER NOT NULL REFERENCES Member(Id) ON DELETE CASCADE,
    YearMonth  TEXT    NOT NULL,                  -- 所属年月 yyyy-MM
    Amount     REAL,                              -- 缴费金额：手动输入 decimal 原值（不舍入）；空=未填；标“/”时必须 NULL
    IsPaid     INTEGER NOT NULL DEFAULT 0,        -- 是否缴纳：1=已缴纳，0=未缴纳（IsSlash=1 时必须为 0）
    IsSlash    INTEGER NOT NULL DEFAULT 0,        -- 是否空缺“/”：1=空缺（不计未缴也不计入基数），0=正常
    CreatedAt  TEXT    NOT NULL,
    UpdatedAt  TEXT    NOT NULL,
    CHECK (IsPaid IN (0,1) AND IsSlash IN (0,1)),
    CHECK (Amount IS NULL OR Amount >= 0),
    CHECK (IsSlash = 0 OR (IsPaid = 0 AND Amount IS NULL))
);
CREATE UNIQUE INDEX UX_DuesRecord_Member_YM ON DuesRecord(MemberId, YearMonth);
CREATE INDEX        IX_DuesRecord_YM        ON DuesRecord(YearMonth);

-- ---------- 3. 未参会预警豁免区间表 ----------
CREATE TABLE AttendanceExemption (
    Id         INTEGER PRIMARY KEY AUTOINCREMENT,
    MemberId   INTEGER NOT NULL REFERENCES Member(Id) ON DELETE CASCADE,
    StartMonth TEXT    NOT NULL,                  -- 豁免起始月 yyyy-MM
    EndMonth   TEXT,                              -- 豁免截止月 yyyy-MM（NULL=持续未结束）
    Reason     TEXT    NOT NULL,                  -- 豁免原因（必填，如长期病休）
    CreatedAt  TEXT    NOT NULL,
    UpdatedAt  TEXT    NOT NULL
);
CREATE INDEX IX_Exemption_Member ON AttendanceExemption(MemberId, StartMonth);

-- ---------- 4. 活动类型字典 ----------
CREATE TABLE ActivityTypeDict (
    TypeCode               TEXT PRIMARY KEY,
    TypeName               TEXT NOT NULL UNIQUE,
    DefaultCountAsOrgLife  INTEGER NOT NULL DEFAULT 0, -- 新建活动时“计入组织生活”默认勾选值
    IsBuiltin              INTEGER NOT NULL DEFAULT 0,
    IsActive               INTEGER NOT NULL DEFAULT 1,
    SortOrder              INTEGER NOT NULL DEFAULT 0,
    Remark                 TEXT
);

-- ---------- 5. 会议、学习和活动统一主表（含支委会） ----------
CREATE TABLE Activity (
    Id                 INTEGER PRIMARY KEY AUTOINCREMENT,
    TypeCode           TEXT    NOT NULL,          -- BranchAssembly/BranchCommittee/... 或 Custom_xxxxxxxx
    TypeName           TEXT    NOT NULL,          -- 类型中文名快照
    Title              TEXT    NOT NULL,          -- 会议/活动名称或主题
    Status             TEXT    NOT NULL DEFAULT 'Plan' CHECK(Status IN ('Plan','Done','Cancelled')),
    IsExpanded         INTEGER NOT NULL DEFAULT 0, -- 是否扩大会议（支委扩大会用）
    GroupName          TEXT,                      -- 小组名称自由文本（仅党小组会等参考填写，无党小组表外键）
    StartTime          TEXT    NOT NULL,          -- yyyy-MM-dd HH:mm
    EndTime            TEXT,                      -- yyyy-MM-dd HH:mm（可空）
    Location           TEXT,
    HostName           TEXT,                      -- 主持人（支委会提示：书记或受托副书记/委员）
    RecorderName       TEXT,                      -- 记录人
    TeacherName        TEXT,                      -- 授课人（党课）
    LectureForm        TEXT,                      -- 授课形式（党课）
    GuestsText         TEXT,                      -- 列席人员（支委会填非支委列席人员，可注明身份）
    ExpectedAdjustNote TEXT,                      -- 应到基数调整说明（手调 ShouldAttend 时填）
    CountAsOrgLife     INTEGER NOT NULL DEFAULT 1, -- 是否计入组织生活考勤（支委会默认 0）
    Topics             TEXT,                      -- 会议议题（多行）
    Content            TEXT    NOT NULL DEFAULT '', -- 会议主要内容/讨论发言要点（Status=Done 时必填非空）
    Decision          TEXT,                       -- 会议决议 / 会议议定事项（多行）
    DutyAndDeadline    TEXT,                      -- 责任分工与完成时限（支委会专属字段，其它会议可留空）
    ImplementationNote TEXT,                      -- 落实情况备注（支委会落实情况；其它活动可作整改进展）
    Remark             TEXT,
    CreatedAt          TEXT    NOT NULL,
    UpdatedAt          TEXT    NOT NULL
);
CREATE INDEX IX_Activity_StartTime ON Activity(StartTime);
CREATE INDEX IX_Activity_TypeCode  ON Activity(TypeCode, StartTime);
CREATE INDEX IX_Activity_Status    ON Activity(Status, StartTime);

-- ---------- 6. 活动出席人员子表 ----------
CREATE TABLE ActivityAttendee (
    Id            INTEGER PRIMARY KEY AUTOINCREMENT,
    ActivityId    INTEGER NOT NULL REFERENCES Activity(Id) ON DELETE CASCADE,
    MemberId      INTEGER REFERENCES Member(Id) ON DELETE CASCADE, -- 本支部党员 ID；临时行可为 NULL
    MemberName    TEXT    NOT NULL,             -- 姓名快照
    ShouldAttend  INTEGER NOT NULL DEFAULT 1,   -- 是否应到（计入应到基数）
    IsPresent     INTEGER NOT NULL DEFAULT 1,   -- 是否出席（1出席/0未出席）
    AbsenceReason TEXT,                         -- 缺席原因（Done 且 ShouldAttend=1 且 IsPresent=0 时必填）
    SortOrder     INTEGER NOT NULL DEFAULT 0,
    CreatedAt     TEXT    NOT NULL,
    CHECK (MemberId IS NOT NULL OR ShouldAttend = 0)
);
CREATE UNIQUE INDEX UX_Attendee_Act_Member ON ActivityAttendee(ActivityId, MemberId) WHERE MemberId IS NOT NULL;
CREATE INDEX        IX_Attendee_Member     ON ActivityAttendee(MemberId, ActivityId);

-- ---------- 7. 民主评议结果明细 ----------
CREATE TABLE DemocraticReview (
    Id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    ActivityId          INTEGER NOT NULL REFERENCES Activity(Id) ON DELETE CASCADE,
    MemberId            INTEGER NOT NULL REFERENCES Member(Id)   ON DELETE CASCADE,
    ExcellentVotes      INTEGER CHECK(ExcellentVotes IS NULL OR ExcellentVotes >= 0),
    QualifiedVotes      INTEGER CHECK(QualifiedVotes IS NULL OR QualifiedVotes >= 0),
    BasicQualifiedVotes INTEGER CHECK(BasicQualifiedVotes IS NULL OR BasicQualifiedVotes >= 0),
    UnqualifiedVotes    INTEGER CHECK(UnqualifiedVotes IS NULL OR UnqualifiedVotes >= 0),
    Grade               TEXT    NOT NULL CHECK(Grade IN ('优秀','合格','基本合格','不合格')),
    Opinion             TEXT,
    Remark              TEXT,
    CreatedAt           TEXT    NOT NULL,
    UpdatedAt           TEXT    NOT NULL
);
CREATE UNIQUE INDEX UX_DemocraticReview_Act_Member ON DemocraticReview(ActivityId, MemberId);

-- ---------- 8. 收支分类字典（按账别 FundType 区分） ----------
CREATE TABLE FundCategory (
    Id        INTEGER PRIMARY KEY AUTOINCREMENT,
    FundType  TEXT    NOT NULL CHECK(FundType IN ('党建经费','党费')), -- 党建经费 / 党费
    Name      TEXT    NOT NULL,
    Direction TEXT    NOT NULL CHECK(Direction IN ('In','Out')),       -- In收入 / Out支出
    SortOrder INTEGER NOT NULL DEFAULT 0,
    IsBuiltin INTEGER NOT NULL DEFAULT 0,
    IsActive  INTEGER NOT NULL DEFAULT 1,
    Remark    TEXT
);
CREATE UNIQUE INDEX UX_FundCategory_Type_Dir_Name ON FundCategory(FundType, Direction, Name);

-- ---------- 9. 支部费用收支流水表（党建经费 / 党费） ----------
CREATE TABLE FundTransaction (
    Id                   INTEGER PRIMARY KEY AUTOINCREMENT,
    FundType             TEXT    NOT NULL CHECK(FundType IN ('党建经费','党费')), -- 账别：党建经费 / 党费
    BizDate              TEXT    NOT NULL,      -- 收支日期 yyyy-MM-dd
    Direction            TEXT    NOT NULL CHECK(Direction IN ('In','Out')),
    CategoryId           INTEGER NOT NULL REFERENCES FundCategory(Id), -- 不级联删：已引用分类禁止物理删除
    CategoryNameSnapshot TEXT    NOT NULL,
    Summary              TEXT    NOT NULL,      -- 摘要
    Amount               REAL    NOT NULL CHECK(Amount > 0), -- 金额必须>0（输入最多2位小数），方向由Direction区分
    VoucherNo            TEXT,                  -- 凭证或发票号码
    HandlerName          TEXT,                  -- 经办人
    ApproverName         TEXT,                  -- 审批人（如支部书记）
    PayMethod            TEXT    NOT NULL DEFAULT '银行转账',
    VoucherCount         INTEGER NOT NULL DEFAULT 0 CHECK(VoucherCount >= 0), -- 凭证/票据张数（纯数字，不管理文件）
    ActivityId           INTEGER REFERENCES Activity(Id) ON DELETE SET NULL, -- ★ 删会议只置空，绝不删钱账
    Remark               TEXT,
    CreatedAt            TEXT    NOT NULL,
    UpdatedAt            TEXT    NOT NULL
);
CREATE INDEX IX_FundTransaction_Type_Date ON FundTransaction(FundType, BizDate);
CREATE INDEX IX_FundTransaction_Category  ON FundTransaction(CategoryId);
CREATE INDEX IX_FundTransaction_Activity  ON FundTransaction(ActivityId);

-- ---------- 10. 应用设置表 ----------
CREATE TABLE AppSetting (
    Key   TEXT PRIMARY KEY,
    Value TEXT
);

-- ============================================================
-- 初始默认设置（共 23 个键；全部为参数，无任何演示业务数据）
-- ============================================================
INSERT INTO AppSetting(Key, Value) VALUES
('DbSchemaVersion',          '1'),
('MaxAutoBackupCount',       '10'),
('LogMaxTotalBytes',         '33554432'),
('OnboardingCompleted',      '0'),
('BranchFullName',           ''),
('BranchSecretary',          ''),
('BranchCommitteeMembers',   ''),
('DuesOverdueWarn1',         '3'),
('DuesOverdueWarn2',         '5'),
('DuesOverdueSerious',       '6'),
('OrgLifeWarnMonths',        '5'),
('OrgLifeSeriousMonths',     '6'),
('OpeningBalance_JG',        '0'),
('OpeningBalance_DF',        '0'),
('IdCardMaskInList',         '1'),
('ExportSensitiveConfirm',   '1'),
('PasswordEnabled',          '0'),
('PasswordSalt',             ''),
('PasswordHash',             ''),
('PasswordIterations',       '20000'),
('WordBodyFont',             '仿宋'),
('WordTitleFont',            '黑体'),
('WordBodyFontSizePt',       '14');

-- ============================================================
-- 预置活动类型字典（9 个内置类型；支委会默认不计入全体党员组织生活考勤）
-- ============================================================
INSERT INTO ActivityTypeDict(TypeCode, TypeName, DefaultCountAsOrgLife, IsBuiltin, IsActive, SortOrder) VALUES
('BranchAssembly',   '支部党员大会',     1, 1, 1, 10),
('BranchCommittee',  '支部委员会会议',   0, 1, 1, 20),
('GroupMeeting',     '党小组会',          1, 1, 1, 30),
('PartyLecture',     '党课',              1, 1, 1, 40),
('ThemePartyDay',    '主题党日',          1, 1, 1, 50),
('OrgLifeMeeting',   '组织生活会',        1, 1, 1, 60),
('DemocraticReview', '民主评议党员',      1, 1, 1, 70),
('GroupStudy',       '集中学习',          0, 1, 1, 80),
('Other',            '其他活动',          0, 1, 1, 90);

-- ============================================================
-- 预置收支分类字典（共 22 行：党建经费 3 收+10 支；党费 3 收+6 支）
-- ============================================================
INSERT INTO FundCategory(FundType, Name, Direction, SortOrder, IsBuiltin, IsActive) VALUES
-- 党建经费 收入（3）
('党建经费', '上级党建经费拨款',       'In',  10, 1, 1),
('党建经费', '单位党建经费支持',       'In',  20, 1, 1),
('党建经费', '其他党建经费收入',       'In',  90, 1, 1),
-- 党建经费 支出（10）
('党建经费', '党员教育培训费',                 'Out', 10, 1, 1),
('党建经费', '党报党刊及学习资料设备费',       'Out', 20, 1, 1),
('党建经费', '三会一课及党建会议活动费',       'Out', 30, 1, 1),
('党建经费', '党内表彰费用',                   'Out', 40, 1, 1),
('党建经费', '困难党员补助慰问费',             'Out', 50, 1, 1),
('党建经费', '受灾救助及受损设施修缮费',       'Out', 60, 1, 1),
('党建经费', '活动场所修缮与设施配置费',       'Out', 70, 1, 1),
('党建经费', '资料印刷与党徽党旗工本费',       'Out', 80, 1, 1),
('党建经费', '财务手续费',                     'Out', 90, 1, 1),
('党建经费', '其他党建支出',                   'Out', 99, 1, 1),
-- 党费 收入（3，手工记账用，绝不自动由党费登记表写入）
('党费', '上级党费下拨/返还',   'In', 10, 1, 1),
('党费', '党员党费收入',        'In', 20, 1, 1),
('党费', '其他党费收入',        'In', 90, 1, 1),
-- 党费 支出（6）
('党费', '党费上缴',            'Out', 10, 1, 1),
('党费', '党员教育培训',        'Out', 20, 1, 1),
('党费', '党报党刊与学习资料',  'Out', 30, 1, 1),
('党费', '支部活动及会议',      'Out', 40, 1, 1),
('党费', '困难党员慰问',        'Out', 50, 1, 1),
('党费', '其他党费支出',        'Out', 60, 1, 1);
