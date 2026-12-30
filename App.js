import {jsxs as _jsxs, jsx as _jsx, Fragment as _Fragment} from "react/jsx-runtime";import { useEffect, useMemo, useRef, useState } from 'react';
import { buildWorkDocx, saveDocx, saveFile, safeFileName } from './docx.js?v=20261230-005531';
import { buildStatementImage } from './wage-image.js?v=20261230-005531';

const APP_VERSION = '2.26.8';

const KEY = 'gongri.v1';
const PROJECTS_KEY = 'gongri.projects.v1';
const ACTIVE_KEY = 'gongri.active.v1';
const RATES_KEY = 'gongri.rates.v1';
const LIVING_KEY = 'gongri.migrate.living.v1';
const APP_BUILD_KEY = 'gongri.web.build.v1';
const MANUAL_KEY = 'gongri.inservice.v1';
const PAYMENTS_KEY = 'gongri.payments.v1';
const PREIMPORT_KEY = 'gongri.preImport.v1';
const STAGING_KEY = 'gongri.import.staging.v1';
const AUTOBACKUP_KEY = 'gongri.autobackup.v1';

/// 写入多个 localStorage 键前先抓一份原值；中途配额满时回滚到这份原值。
/// 先移除导入快照腾出空间，回滚成功后再尽量把原来的撤销快照放回去。
function rollbackStoredValues(previous, mainKeys, snapshotKey) {
  try {
    if (snapshotKey) localStorage.removeItem(snapshotKey);
    for (const key of mainKeys) {
      if (previous[key] === null) localStorage.removeItem(key);
      else localStorage.setItem(key, previous[key]);
    }
    if (snapshotKey && previous[snapshotKey] !== null) {
      try {
        localStorage.setItem(snapshotKey, previous[snapshotKey]);
      } catch (error) {}
    }
    return true;
  } catch (error) {
    return false;
  }
}

const pad = (value) => String(value).padStart(2, '0');
const iso = (date) => `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
const fromISO = (text) => {
  const [year, month, day] = text.split('-').map(Number);
  return new Date(year, month - 1, day);
};
const todayISO = () => iso(new Date());

/// 金额按分四舍五入。先缩放到“分”，给浮点误差留一点余量；
/// 否则 128.17 × 0.5 这类半分钱会被二进制误差舍成 64.08（应为 64.09）。
const round2 = (value) => {
  const number = Number(value);
  if (!Number.isFinite(number)) return number;
  if (number === 0) return 0;
  const scaled = Math.abs(number) * 100;
  const rounded = Math.round(scaled + scaled * Number.EPSILON * 4) / 100;
  return number < 0 ? -rounded : rounded;
};

/// 支账：按项目 / 日期区间取，金额求和。
const pickPayments = (payments, projectId, start, end) =>
  (payments || []).filter(
    (item) =>
      item.projectId === projectId &&
      (!start || item.date >= start) &&
      (!end || item.date <= end)
  );
const sumPayments = (list) =>
  round2((list || []).reduce((sum, item) => sum + (Number(item.amount) || 0), 0));
const paymentsOnDate = (payments, projectId, date) =>
  (payments || []).filter((item) => item.projectId === projectId && item.date === date);

/// 余额展示：负的不是「支账」，是超支，要显示超了多少。
const balanceView = (wage, paid, positiveLabel) => {
  const balance = round2(wage - paid);
  return balance < 0
    ? { label: '超支', value: round2(-balance), negative: true }
    : { label: positiveLabel, value: balance, negative: false };
};
/// 2.5 记成 "2.5"，2 记成 "2"。
const trim = (value) => String(round2(value));

const amountFmt = new Intl.NumberFormat('zh-CN', { maximumFractionDigits: 2 });
const moneyFmt = new Intl.NumberFormat('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

const yuan = (value) => `¥${moneyFmt.format(round2(value))}`;
// 月历格子里的金额：整数不显示 .00，省地方。
const calYuan = (value) => `¥${amountFmt.format(round2(value))}`;
/// 时薪 / 加班时薪展示：四舍五入到元，只显示整数；计算工资仍按精确到分的时薪。
const roundHourly = (value) => {
  const number = Number(value);
  return Number.isFinite(number) ? Math.round(number) : 0;
};
const hourlyYuan = (value) => `¥${amountFmt.format(roundHourly(value))}`;

/// 一天按几小时折时薪、加班几小时算一个工日，都可以在项目设置里改。
const DEFAULT_NORM_HOURS = 9;
const DEFAULT_OT_HOURS = 6;

const monthOf = (date) => `${date.getFullYear()}-${pad(date.getMonth() + 1)}`;
const shiftMonthKey = (key, delta) => {
  const [year, month] = key.split('-').map(Number);
  return monthOf(new Date(year, month - 1 + delta, 1));
};

const monthLabel = (key) => {
  const [year, month] = String(key).split('-');
  return `${year}年${Number(month)}月`;
};

const dayLabel = (text) => {
  const date = fromISO(text);
  return `${date.getMonth() + 1}月${date.getDate()}日`;
};

/// 农历新年（正月初一）的公历日期，用来划分「本年度」：从今年春节到明年春节前一天。
const LUNAR_NEW_YEAR = {
  2015: '2015-02-19', 2016: '2016-02-08', 2017: '2017-01-28', 2018: '2018-02-16',
  2019: '2019-02-05', 2020: '2020-01-25', 2021: '2021-02-12', 2022: '2022-02-01',
  2023: '2023-01-22', 2024: '2024-02-10', 2025: '2025-01-29', 2026: '2026-02-17',
  2027: '2027-02-06', 2028: '2028-01-26', 2029: '2029-02-13', 2030: '2030-02-03',
  2031: '2031-01-23', 2032: '2032-02-11', 2033: '2033-01-31', 2034: '2034-02-19',
  2035: '2035-02-08', 2036: '2036-01-28', 2037: '2037-02-15', 2038: '2038-02-04',
  2039: '2039-01-24', 2040: '2040-02-12', 2041: '2041-02-01', 2042: '2042-01-22',
  2043: '2043-02-10', 2044: '2044-01-30', 2045: '2045-02-17',
};

function lunarYearRange() {
  const today = todayISO();
  const starts = Object.values(LUNAR_NEW_YEAR).sort();
  const start = [...starts].reverse().find((day) => day <= today);
  const next = starts.find((day) => day > today);
  if (!start || !next) {
    const year = today.slice(0, 4);
    return { start: `${year}-01-01`, end: `${year}-12-31` };
  }
  const endDate = fromISO(next);
  endDate.setDate(endDate.getDate() - 1);
  return { start, end: iso(endDate) };
}

const describeMissingDays = (days) => {
  if (days.length === 1) return dayLabel(days[0]);
  const first = days[0];
  const last = days[days.length - 1];
  const span = (fromISO(last) - fromISO(first)) / 86400000 + 1;
  if (span === days.length) return `${dayLabel(first)}—${dayLabel(last)}`;
  return `${days.slice(0, 3).map(dayLabel).join('、')} 等`;
};

const dateLabel = (text) => {
  if (!text) return '';
  const date = fromISO(text);
  return `${date.getFullYear()}年${date.getMonth() + 1}月${date.getDate()}日`;
};

/// 加班小时数：结束早于开始就当作跨到第二天。
function overtimeHours(overtime) {
  if (!overtime || !overtime.start || !overtime.end) return 0;
  const [startHour, startMinute] = overtime.start.split(':').map(Number);
  const [endHour, endMinute] = overtime.end.split(':').map(Number);
  let minutes = endHour * 60 + endMinute - (startHour * 60 + startMinute);
  if (minutes < 0) minutes += 24 * 60;
  return round2(minutes / 60);
}

/// 只有收款（发生活费）、没有工日和加班的记录。
/// 支账的几种类型：生活费 / 借支 / 罚款 / 结清工资。旧记录存在 note='living'。
const KIND_LABELS = {
  living: '生活费',
  loan: '借支',
  fine: '罚款扣款',
  settle: '结清工资',
};
const recordKind = (record) => {
  if (record.kind && KIND_LABELS[record.kind]) return record.kind;
  if (record.note === 'living' || record.note === 'wage') return 'living';
  return '';
};
const kindLabel = (kind) => KIND_LABELS[kind] || '';

/// 上午 / 下午：新记录存在 half，旧记录还在 note 里。
const recordHalf = (record) => {
  if (record.half === 'am' || record.half === 'pm') return record.half;
  if (record.note === 'am' || record.note === 'pm') return record.note;
  return null;
};
const recordLiving = (record) => Boolean(recordKind(record));

const isPaymentOnly = (record, dayPayments) =>
  (dayPayments || []).length > 0 &&
  (Number(record.days) || 0) === 0 &&
  overtimeHours(record.overtime) === 0;

/// 一条记录的工资：工日 × 日薪 + 加班小时 × 加班时薪，按分取整。
/// 记录里存了当时的费率就用它，改日薪不会回头改旧账。
function recordWage(record, daily, otHourly) {
  const days = Number(record.days) || 0;
  const dayRate = Number(record.daily) > 0 ? Number(record.daily) : daily;
  const otRate =
    record.otHourly === 0 || Number(record.otHourly) > 0 ? Number(record.otHourly) : otHourly;
  return round2(days * dayRate + overtimeHours(record.overtime) * otRate);
}

/// 一个项目的日薪、工时和两个时薪：时薪按正常工时折，加班时薪按加班折算小时折。
function projectRates(project) {
  const daily = Number(project && project.daily) > 0 ? Number(project.daily) : 0;
  const normHours =
    Number(project && project.normHours) > 0 ? Number(project.normHours) : DEFAULT_NORM_HOURS;
  const otHours = Number(project && project.otHours) > 0 ? Number(project.otHours) : DEFAULT_OT_HOURS;
  return {
    daily,
    normHours,
    otHours,
    hourly: round2(daily / normHours),
    otHourly: round2(daily / otHours),
  };
}

/// 项目名太长时拆成两行：「××建设项目（××院区）」显示成主名 + 括号里的说明。
function splitProjectName(name) {
  const text = (name || '').trim();
  const matched = text.match(/^([^（(]+?)\s*([（(].+[）)])$/);
  if (matched) return { main: matched[1].trim(), sub: matched[2].trim() };
  return { main: text, sub: '' };
}

function normalizeProject(project, index) {
  const source = project && typeof project === 'object' ? project : {};
  return {
    id: typeof source.id === 'string' && source.id ? source.id : `p${index + 1}`,
    name: typeof source.name === 'string' ? source.name : '',
    daily: Number(source.daily) > 0 ? Number(source.daily) : 0,
    status: source.status === 'active' || source.status === 'left' ? source.status : '',
    normHours: Number(source.normHours) > 0 ? Number(source.normHours) : DEFAULT_NORM_HOURS,
    otHours: Number(source.otHours) > 0 ? Number(source.otHours) : DEFAULT_OT_HOURS,
  };
}

function readPayments() {
  try {
    const saved = JSON.parse(localStorage.getItem(PAYMENTS_KEY));
    if (Array.isArray(saved)) {
      return saved.filter((item) => item && typeof item.date === 'string');
    }
  } catch (error) {}
  return null;
}

function readRecords() {
  try {
    const saved = JSON.parse(localStorage.getItem(KEY));
    if (Array.isArray(saved)) {
      return saved.filter((item) => item && typeof item.date === 'string');
    }
  } catch (e) {}
  return [];
}

/// 旧版只有一份项目和一份设置。这里把它们迁成第一条项目，旧记录补上 projectId。
function loadInitialData() {
  const records = readRecords();
  let projects = [];
  let migrated = false;
  try {
    const saved = JSON.parse(localStorage.getItem(PROJECTS_KEY));
    if (Array.isArray(saved) && saved.length > 0) {
      projects = saved.map(normalizeProject);
      migrated = true;
    }
  } catch (e4) {}

  if (!migrated) {
    let legacy = {};
    try {
      legacy = JSON.parse(localStorage.getItem(RATES_KEY)) || {};
    } catch (e5) {}
    const daily = Number(legacy.daily) > 0 ? Number(legacy.daily) : 0;
    let otHours = DEFAULT_OT_HOURS;
    // 旧版可能手填过加班时薪，换算成「几小时一个工」，金额保持不变。
    const legacyHourly = Number(legacy.hourly);
    if (daily > 0 && legacyHourly > 0) {
      const derived = round2(daily / legacyHourly);
      if (derived >= 1 && derived <= 24) otHours = derived;
    }
    projects = [
      normalizeProject(
        {
          id: 'p1',
          name: typeof legacy.project === 'string' ? legacy.project : '',
          daily,
          normHours: DEFAULT_NORM_HOURS,
          otHours,
        },
        0
      ),
    ];
  }

  const firstId = projects[0].id;
  let stamped = false;
  const withProject = records.map((record) => {
    if (record.projectId && projects.some((project) => project.id === record.projectId)) {
      return record;
    }
    stamped = true;
    return { ...record, projectId: firstId };
  });

  // 老记录没有费率快照：用现在的费率补一次，之后改日薪不再回头改旧账
  let rateStamped = false;
  const withRates = withProject.map((record) => {
    if (Number(record.daily) > 0) return record;
    const project = projects.find((item) => item.id === record.projectId);
    const rates = projectRates(project);
    if (!(rates.daily > 0)) return record;
    rateStamped = true;
    return { ...record, daily: rates.daily, otHourly: rates.otHourly };
  });

  const savedActive = (() => {
    try {
      return localStorage.getItem(ACTIVE_KEY);
    } catch (e6) {
      return null;
    }
  })();
  const activeId = projects.some((project) => project.id === savedActive) ? savedActive : firstId;

  try {
    if (!migrated || stamped) {
      localStorage.setItem(PROJECTS_KEY, JSON.stringify(projects));
    }
    if (stamped || rateStamped) localStorage.setItem(KEY, JSON.stringify(withRates));
    localStorage.setItem(ACTIVE_KEY, activeId);
  } catch (e8) {
    // 隐私模式 / 配额满：先照常跑，不白屏
  }

  // 支账从记录里拆出来：一条记录一个 paid → 一条独立支账
  let payments = readPayments();
  let split = false;
  let finalRecords = withRates;
  if (payments === null) {
    payments = [];
    split = true;
    finalRecords = withRates.map((record) => {
      const amount = Number(record.paid) || 0;
      if (amount <= 0) {
        return record.paid || record.kind ? { ...record, paid: 0, kind: '' } : record;
      }
      payments.push({
        id: `pay-${record.id}`,
        projectId: record.projectId,
        date: record.date,
        kind: recordKind(record) || 'living',
        amount: round2(amount),
        createdAt: record.date,
      });
      return { ...record, paid: 0, kind: '' };
    });
  }

  try {
    if (split) {
      localStorage.setItem(PAYMENTS_KEY, JSON.stringify(payments));
      localStorage.setItem(KEY, JSON.stringify(finalRecords));
    }
    if (!migrated || stamped) {
      localStorage.setItem(PROJECTS_KEY, JSON.stringify(projects));
    }
    if (stamped || rateStamped) localStorage.setItem(KEY, JSON.stringify(finalRecords));
    localStorage.setItem(ACTIVE_KEY, activeId);
  } catch (e8) {
    // 隐私模式 / 配额满：先照常跑，不白屏
  }

  return { projects, records: finalRecords, payments, activeId };
}

/// 发工资、生活费统一成生活费：旧记录的 note 一次性改掉。
function applyLivingMigration(data) {
  try {
    if (localStorage.getItem(LIVING_KEY)) return data;
    const records = data.records.map((record) =>
      record.note === 'wage' ? { ...record, note: 'living' } : record
    );
    localStorage.setItem(KEY, JSON.stringify(records));
    localStorage.setItem(LIVING_KEY, '1');
    return { ...data, records };
  } catch (e8) {
    return data;
  }
}

let BOOT = loadInitialData();
BOOT = applyLivingMigration(BOOT);

const newestFirst = (a, b) => {
  if (a.date !== b.date) return a.date < b.date ? 1 : -1;
  return String(a.id) < String(b.id) ? 1 : -1;
};

const inRange = (date, start, end) => date >= start && date <= end;

const dayShift = (text, delta) => {
  const date = fromISO(text);
  date.setDate(date.getDate() + delta);
  return iso(date);
};

/// 某个项目在这个月里、指定日期之前没有记录的日子（升序）。
function missingDays(records, projectId, monthKey, beforeISO) {
  const [year, month] = monthKey.split('-').map(Number);
  const total = new Date(year, month, 0).getDate();
  const taken = new Set(
    records
      .filter((record) => record.projectId === projectId && record.date.slice(0, 7) === monthKey)
      .map((record) => record.date)
  );
  const list = [];
  for (let day = 1; day <= total; day += 1) {
    const key = `${monthKey}-${pad(day)}`;
    if (key >= beforeISO) break;
    if (!taken.has(key)) list.push(key);
  }
  return list;
}

export default function App() {
  const [projects, setProjects] = useState(BOOT.projects);
  const [records, setRecords] = useState(BOOT.records);
  const [payments, setPayments] = useState(BOOT.payments || []);
  const [activeId, setActiveId] = useState(BOOT.activeId);
  const [cursor, setCursor] = useState(() => {
    const now = new Date();
    return { y: now.getFullYear(), m: now.getMonth() };
  });
  const [tab, setTab] = useState('work');
  const [aboutOpen, setAboutOpen] = useState(false);
  const [toast, setToast] = useState(null);
  const [storageError, setStorageError] = useState(false);
  const [ledgerOpen, setLedgerOpen] = useState(false);
  const [editingPayment, setEditingPayment] = useState(null);
  const [autoBackupAt, setAutoBackupAt] = useState(() => {
    try {
      const raw = JSON.parse(localStorage.getItem(AUTOBACKUP_KEY));
      return raw && raw.at ? Number(raw.at) : 0;
    } catch (error) {
      return 0;
    }
  });
  const toastTimer = useRef(null);
  const showToast = (text, action, label, duration) => {
    setToast({ text, action, label });
    if (toastTimer.current) clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(
      () => setToast(null),
      duration || (action ? 5200 : 2600)
    );
  };
  const hideToast = () => {
    setToast(null);
    if (toastTimer.current) clearTimeout(toastTimer.current);
  };
  const [backupAt, setBackupAt] = useState(() => {
    try {
      return Number(localStorage.getItem('gongri.backupAt.v1')) || 0;
    } catch (error) {
      return 0;
    }
  });
  const [detailProject, setDetailProject] = useState(null);
  const [editing, setEditing] = useState(null);
  const [editingProject, setEditingProject] = useState(null);
  const [menuProject, setMenuProject] = useState(null);
  const [exporting, setExporting] = useState(false);
  const [batch, setBatch] = useState(null);
  const [manualInService, setManualInService] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem(MANUAL_KEY));
      return saved && saved.id ? saved : null;
    } catch (error) {
      return null;
    }
  });
  // 有面板打开时锁住底页滚动、暂停自动更新，并把底页轻轻缩小。
  const sheetOpen = Boolean(
    editing ||
      menuProject ||
      editingProject ||
      exporting ||
      aboutOpen ||
      detailProject ||
      batch ||
      ledgerOpen ||
      editingPayment
  );

  useEffect(() => {
    try {
      localStorage.setItem(MANUAL_KEY, JSON.stringify(manualInService));
    } catch (error) {}
  }, [manualInService]);

  // 月历是默认视图；切到列表只在这次看记工时有效，
  // 离开记工页或重开工具都会回到月历，不会被“上次选了列表”一直粘住。
  const [calMode, setCalMode] = useState(true);

  const chooseView = (mode) => setCalMode(mode === 'cal');

  useEffect(() => {
    if (tab !== 'work') setCalMode(true);
  }, [tab]);

  // 老版本存过视图选择，清掉免得看着像“设置没生效”
  useEffect(() => {
    try {
      localStorage.removeItem('gongri.viewmode.v1');
      localStorage.removeItem('gongri.import.2026-07-md.v1');
      localStorage.removeItem('gongri.import.changqing74.v1');
      localStorage.removeItem(STAGING_KEY);
    } catch (error) {}
  }, []);

  // 网页版首屏有一层静态开屏（index.html 的 #boot-splash）：React 起来就接过来，
  // 不管这次要不要播开屏，都要把它收掉、把状态栏颜色还回去。
  useEffect(() => {
    const boot = document.getElementById('boot-splash');
    if (boot) boot.remove();
  }, []);

  const [booting, setBooting] = useState(() => {
    try {
      return (
        !sessionStorage.getItem('gongri.skipSplash.v1') &&
        !sessionStorage.getItem('gongri.splashShown.v1')
      );
    } catch (error) {
      return true;
    }
  });
  useEffect(() => {
    if (!booting) {
      restoreThemeColor();
      return undefined;
    }
    const timer = setTimeout(restoreThemeColor, 1600);
    return () => clearTimeout(timer);
  }, [booting]);

  const pendingUpdate = useRef(null);
  const importRef = useRef(null);

  /// 网页版：发现线上有新构建时，提示更新（小程序里取不到 version.json，会静默跳过）。
  useEffect(() => {
    let alive = true;
    const check = async () => {
      try {
        const response = await fetch(`./version.json?t=${Date.now()}`, { cache: 'no-store' });
        if (!response.ok) return;
        const data = await response.json();
        const build = String((data && data.build) || '');
        if (!build || !alive) return;
        let stored = '';
        try {
          stored = localStorage.getItem(APP_BUILD_KEY) || '';
        } catch (error) {}
        if (!stored) {
          try {
            localStorage.setItem(APP_BUILD_KEY, build);
          } catch (error) {}
          return;
        }
        if (stored !== build) {
          try {
            localStorage.setItem(APP_BUILD_KEY, build);
          } catch (error) {}
          // 正在填表/弹层时先记下来，等关掉再刷新，免得丢掉没保存的输入。
          if (document.querySelector('.sheet')) {
            pendingUpdate.current = build;
          } else {
            try {
              sessionStorage.setItem('gongri.skipSplash.v1', '1');
            } catch (error) {}
            location.replace(`${location.pathname}?v=${encodeURIComponent(build)}`);
          }
        }
      } catch (error) {}
    };
    const timer = setTimeout(check, 1500);
    const onVisible = () => {
      if (document.visibilityState === 'visible') check();
    };
    document.addEventListener('visibilitychange', onVisible);
    return () => {
      alive = false;
      clearTimeout(timer);
      document.removeEventListener('visibilitychange', onVisible);
    };
  }, []);

  useEffect(() => {
    try {
      sessionStorage.removeItem('gongri.skipSplash.v1');
      if (booting) sessionStorage.setItem('gongri.splashShown.v1', '1');
    } catch (error) {}
  }, []);

  useEffect(() => {
    try {
      if (navigator.storage && typeof navigator.storage.persist === 'function') {
        Promise.resolve(navigator.storage.persist()).catch(() => {});
      }
    } catch (error) {}
  }, []);

  useEffect(() => {
    if (!pendingUpdate.current || sheetOpen) return;
    try {
      sessionStorage.setItem('gongri.skipSplash.v1', '1');
    } catch (error) {}
    location.replace(`${location.pathname}?v=${encodeURIComponent(pendingUpdate.current)}`);
  }, [sheetOpen]);

  useEffect(() => {
    try {
      const serialized = JSON.stringify(records);
      if (localStorage.getItem(KEY) !== serialized) localStorage.setItem(KEY, serialized);
    } catch (error) {
      setStorageError(true);
    }
  }, [records]);

  useEffect(() => {
    try {
      const serialized = JSON.stringify(payments);
      if (localStorage.getItem(PAYMENTS_KEY) !== serialized) {
        localStorage.setItem(PAYMENTS_KEY, serialized);
      }
    } catch (error) {
      setStorageError(true);
    }
  }, [payments]);

  // 本机快照：真正修改数据后，3 秒后保留“这次修改前”的状态，用于误删后恢复。
  // 仅打开/刷新页面或刚恢复完时不覆盖已有快照。它仍在同一 localStorage，不防手机重置。
  const previousSnapshotRef = useRef(null);
  useEffect(() => {
    const current = { projects, records, payments };
    const previous = previousSnapshotRef.current;
    previousSnapshotRef.current = current;
    if (!previous) return undefined;
    const timer = setTimeout(() => {
      try {
        localStorage.setItem(
          AUTOBACKUP_KEY,
          JSON.stringify({ at: Date.now(), ...previous })
        );
        setAutoBackupAt(Date.now());
      } catch (error) {
        // 空间不够就放弃本机快照，不打扰用户
      }
    }, 3000);
    return () => clearTimeout(timer);
  }, [projects, records, payments]);

  useEffect(() => {
    try {
      const serialized = JSON.stringify(projects);
      if (localStorage.getItem(PROJECTS_KEY) !== serialized) {
        localStorage.setItem(PROJECTS_KEY, serialized);
      }
    } catch (error) {
      setStorageError(true);
    }
  }, [projects]);

  useEffect(() => {
    try {
      if (localStorage.getItem(ACTIVE_KEY) !== activeId) localStorage.setItem(ACTIVE_KEY, activeId);
    } catch (error) {
      setStorageError(true);
    }
  }, [activeId]);

  // 同一浏览器的另一个标签/窗口保存后，把新数据同步进来；否则旧页面会用旧数组
  // 把对方刚记的记录整表覆盖掉。写入 effect 会先比较 localStorage，避免来回乒乓。
  useEffect(() => {
    const onStorage = (event) => {
      if (event.storageArea !== localStorage) return;
      try {
        if (event.key === KEY) {
          const next = JSON.parse(event.newValue);
          if (Array.isArray(next)) {
            setRecords(next.filter((item) => item && typeof item.date === 'string'));
          }
        } else if (event.key === PAYMENTS_KEY) {
          const next = JSON.parse(event.newValue);
          if (Array.isArray(next)) {
            setPayments(next.filter((item) => item && typeof item.date === 'string'));
          }
        } else if (event.key === PROJECTS_KEY) {
          const next = JSON.parse(event.newValue);
          if (Array.isArray(next) && next.length > 0) {
            // 另一个标签新建的项目也先记下 0 基准，第一次在「我的」看到时从 0 滚动。
            next.forEach((project) => {
              if (project && project.id && !lastShownAmounts.has(`card-${project.id}`)) {
                lastShownAmounts.set(`card-${project.id}`, 0);
              }
            });
            setProjects(next);
          }
        } else if (event.key === ACTIVE_KEY && event.newValue) {
          setActiveId(event.newValue);
        } else if (event.key === null) {
          // 另一个标签把整个站点数据清空了，当前页面也回到空库，别再用旧状态写回去。
          location.reload();
        }
      } catch (error) {}
    };
    window.addEventListener('storage', onStorage);
    return () => window.removeEventListener('storage', onStorage);
  }, []);

  const activeProject = projects.find((project) => project.id === activeId) || projects[0];

  /// 在职状态按项目各自算：手动设过就听手动的，否则看自己最近 30 天有没有上工（工日或加班）。
  const inServiceIds = useMemo(() => {
    const today = todayISO();
    const ids = [];
    projects.forEach((project) => {
      if (project.status === 'left') return;
      if (project.status === 'active') {
        ids.push(project.id);
        return;
      }
      let last = '';
      records.forEach((record) => {
        if (record.projectId !== project.id) return;
        if ((Number(record.days) || 0) <= 0 && overtimeHours(record.overtime) <= 0) return;
        if (record.date > last) last = record.date;
      });
      if (!last) {
        if (project.id === activeId) ids.push(project.id);
        return;
      }
      if ((fromISO(today) - fromISO(last)) / 86400000 <= 30) ids.push(project.id);
    });
    return ids;
  }, [projects, records, activeId]);

  const inServiceId = inServiceIds.length > 0 ? inServiceIds[0] : null;
  const rates = projectRates(activeProject);

  const now = new Date();
  const monthKey = `${cursor.y}-${pad(cursor.m + 1)}`;

  const activeRecords = useMemo(
    () => records.filter((record) => record.projectId === activeProject.id),
    [records, activeProject.id]
  );

  const monthRecords = useMemo(
    () => activeRecords.filter((record) => record.date.slice(0, 7) === monthKey).sort(newestFirst),
    [activeRecords, monthKey]
  );

  // 这个月只有支账、没有出勤记录的日子
  const onlyPaymentDays = useMemo(() => {
    const withRecord = new Set(monthRecords.map((record) => record.date));
    return (payments || [])
      .filter(
        (item) =>
          item.projectId === activeProject.id &&
          item.date.slice(0, 7) === monthKey &&
          !withRecord.has(item.date)
      )
      .sort((a, b) => (a.date < b.date ? 1 : -1));
  }, [payments, monthRecords, activeProject.id, monthKey]);

  const calendarCells = useMemo(() => {
    const [year, monthNumber] = monthKey.split('-').map(Number);
    const total = new Date(year, monthNumber, 0).getDate();
    const lead = (new Date(year, monthNumber - 1, 1).getDay() + 6) % 7;
    const taken = new Map();
    for (const record of activeRecords) {
      if (record.date.slice(0, 7) !== monthKey) continue;
      taken.set(record.date, record);
    }
    const cells = [];
    for (let index = 0; index < lead; index += 1) cells.push(null);
    for (let day = 1; day <= total; day += 1) {
      const key = `${monthKey}-${pad(day)}`;
      cells.push({ day, key, record: taken.get(key) || null });
    }
    return cells;
  }, [activeRecords, monthKey]);

  const totalDays = monthRecords.reduce((sum, record) => sum + (Number(record.days) || 0), 0);
  const totalHours = monthRecords.reduce((sum, record) => sum + overtimeHours(record.overtime), 0);
  const totalWage = monthRecords.reduce(
    (sum, record) => sum + recordWage(record, rates.daily, rates.otHourly),
    0
  );
  // 支账独立成流水：只算这个项目、这个月发生的支账
  const monthPayments = pickPayments(
    payments,
    activeProject ? activeProject.id : '',
    `${monthKey}-01`,
    `${monthKey}-31`
  );
  const totalPaid = sumPayments(monthPayments);
  const monthBalance = round2(totalWage - totalPaid);
  const monthView = balanceView(totalWage, totalPaid, '本月应得余额');

  const viewingMonth = `${cursor.y}-${pad(cursor.m + 1)}`;
  const todayMonth = monthOf(now);
  // 上/下个月：就在相邻月份之间走，没记录的月份也能点进去看
  const shift = (delta) => {
    const [year, month] = shiftMonthKey(viewingMonth, delta).split('-').map(Number);
    setCursor({ y: year, m: month - 1 });
  };

  const backToNow = () => setCursor({ y: now.getFullYear(), m: now.getMonth() });

  const save = (record, payment, removePaymentId) => {
    // 记下这条记录当时的费率，以后改日薪不会回头改旧账
    const ownProject = projects.find((item) => item.id === record.projectId);
    const ownRates = projectRates(ownProject);
    const nextRecord = {
      ...record,
      daily: Number(record.daily) > 0 ? record.daily : ownRates.daily > 0 ? ownRates.daily : undefined,
      otHourly:
        record.otHourly === 0 || Number(record.otHourly) > 0
          ? record.otHourly
          : ownRates.daily > 0
            ? ownRates.otHourly
            : undefined,
    };
    // 同一个项目里一天只留一条：同一天的旧记录被这条替换。
    setRecords((list) => [
      ...list.filter(
        (item) =>
          item.id !== nextRecord.id &&
          !(item.projectId === nextRecord.projectId && item.date === nextRecord.date)
      ),
      nextRecord,
    ]);
    if ((payment && payment.amount > 0) || removePaymentId) {
      setPayments((list) => {
        const remaining = removePaymentId
          ? list.filter((item) => item.id !== removePaymentId)
          : list;
        if (!payment || !(payment.amount > 0)) return remaining;
        const previous = list.find((item) => item.id === payment.id);
        const entry = {
          ...payment,
          id: payment.id || `pay-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`,
          createdAt: previous?.createdAt || todayISO(),
        };
        return [...remaining.filter((item) => item.id !== entry.id), entry];
      });
    }
    const [y, m] = record.date.split('-').map(Number);
    setCursor({ y, m: m - 1 });
    setEditing(null);
  };

  const remove = (id) => {
    const target = records.find((item) => item.id === id);
    if (!target) return;
    const dayPayments = paymentsOnDate(payments, target.projectId, target.date);
    if (dayPayments.length > 0) {
      const total = sumPayments(dayPayments);
      if (!confirm(`这天还有 ${dayPayments.length} 笔支账（${yuan(total)}），一起删掉吗？`)) {
        return;
      }
    }
    const snapshotPayments = dayPayments;
    setRecords((list) => list.filter((item) => item.id !== id));
    if (dayPayments.length > 0) {
      const ids = new Set(dayPayments.map((item) => item.id));
      setPayments((list) => list.filter((item) => !ids.has(item.id)));
    }
    setEditing(null);
    showToast(
      '已删除这条记录',
      () => {
        setRecords((list) => [...list, target]);
        if (snapshotPayments.length > 0) {
          setPayments((list) => [...list, ...snapshotPayments]);
        }
        hideToast();
      },
      '撤销'
    );
  };

  const undoImport = () => {
    try {
      const snapshot = JSON.parse(localStorage.getItem(PREIMPORT_KEY));
      if (!snapshot || !Array.isArray(snapshot.projects)) return;
      localStorage.setItem(PROJECTS_KEY, JSON.stringify(snapshot.projects));
      localStorage.setItem(KEY, JSON.stringify(snapshot.records));
      localStorage.setItem(PAYMENTS_KEY, JSON.stringify(snapshot.payments || []));
      localStorage.removeItem(PREIMPORT_KEY);
      location.reload();
    } catch (error) {}
  };

  const saveProject = (draft) => {
    if (draft.id) {
      setProjects((list) =>
        list.map((project) => (project.id === draft.id ? { ...project, ...draft } : project))
      );
      setActiveId(draft.id);
    } else {
      const id = `p-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
      // 新项目起始余额是 0，先记下基准，之后第一次记工回「我的」也能滚动到新值。
      lastShownAmounts.set(`card-${id}`, 0);
      setProjects((list) => [
        ...list,
        {
          id,
          name: draft.name,
          daily: draft.daily,
          normHours: draft.normHours,
          otHours: draft.otHours,
        },
      ]);
      setActiveId(id);
      setTab('work');
    }
    setEditingProject(null);
  };

  const askDeleteProject = (project) => {
    setMenuProject(null);
    if (projects.length <= 1) return;
    const count = records.filter((record) => record.projectId === project.id).length;
    const payCount = payments.filter((item) => item.projectId === project.id).length;
    const name = project.name || '未命名项目';
    if (
      !confirm(
        `删除「${name}」？\n将一并删除 ${count} 条记录${payCount > 0 ? `、${payCount} 笔支账` : ''}，不能恢复。`
      )
    )
      return;
    deleteProject(project);
  };

  const deleteProject = (project) => {
    if (projects.length <= 1) return;
    const removedRecords = records.filter((record) => record.projectId === project.id);
    const removedPayments = payments.filter((item) => item.projectId === project.id);
    const next = projects.filter((item) => item.id !== project.id);
    setProjects(next);
    setRecords((list) => list.filter((record) => record.projectId !== project.id));
    setPayments((list) => list.filter((item) => item.projectId !== project.id));
    if (activeId === project.id) setActiveId(next[0].id);
    setEditingProject(null);
    // 删项目也能撤销，连它的记录一起放回来
    showToast(
      `已删除项目「${project.name || '未命名项目'}」`,
      () => {
        setProjects((list) => [...list, project]);
        setRecords((list) => [...list, ...removedRecords]);
        if (removedPayments.length > 0) {
          setPayments((list) => [...list, ...removedPayments]);
        }
        setActiveId(project.id);
        hideToast();
      },
      '撤销',
      7000
    );
  };

  /// 把所有项目和记录导出成 JSON，换手机或清数据前备份用。
  const exportData = async () => {
    try {
      const payload = {
        app: 'gongri',
        version: 1,
        exportedAt: new Date().toISOString(),
        projects,
        records,
        payments,
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const result = await saveFile(blob, `记工数据_${todayISO()}.json`, 'application/json');
      if (result === 'cancelled') return;
      try {
        const now = Date.now();
        localStorage.setItem('gongri.backupAt.v1', String(now));
        setBackupAt(now);
      } catch (error) {}
      showToast('已发起导出，请确认文件已保存到手机外');
    } catch (error) {
      showToast('导出没有成功，请再试一次');
    }
  };

  /// 从本机快照恢复：找回最近一次修改前的数据。
  const restoreAutoBackup = () => {
    let snapshot = null;
    try {
      snapshot = JSON.parse(localStorage.getItem(AUTOBACKUP_KEY));
    } catch (error) {
      snapshot = null;
    }
    if (!snapshot || !Array.isArray(snapshot.projects) || !Array.isArray(snapshot.records)) {
      alert('还没有本机快照可以恢复。');
      return;
    }
    const when = new Date(Number(snapshot.at) || Date.now());
    const stamp = `${when.getMonth() + 1}月${when.getDate()}日 ${pad(when.getHours())}:${pad(
      when.getMinutes()
    )}`;
    if (
      !confirm(
        `恢复 ${stamp} 的本机快照（修改前）？\n会覆盖现在的 ${projects.length} 个项目、${records.length} 条记录、${payments.length} 笔支账。`
      )
    ) {
      return;
    }
    const previous = {};
    try {
      for (const key of [PROJECTS_KEY, KEY, PAYMENTS_KEY, ACTIVE_KEY, PREIMPORT_KEY]) {
        previous[key] = localStorage.getItem(key);
      }
    } catch (error) {
      alert('无法读取本地存储，恢复没有完成。');
      return;
    }
    try {
      localStorage.setItem(PREIMPORT_KEY, JSON.stringify({ projects, records, payments }));
      localStorage.setItem(PROJECTS_KEY, JSON.stringify(snapshot.projects));
      localStorage.setItem(KEY, JSON.stringify(snapshot.records));
      localStorage.setItem(PAYMENTS_KEY, JSON.stringify(snapshot.payments || []));
      localStorage.setItem(ACTIVE_KEY, snapshot.projects[0].id);
    } catch (error) {
      const restored = rollbackStoredValues(
        previous,
        [PROJECTS_KEY, KEY, PAYMENTS_KEY, ACTIVE_KEY],
        PREIMPORT_KEY
      );
      alert(
        restored
          ? '存储空间不足，恢复没有完成，原来的数据还在。'
          : '恢复没有完成，而且回滚时又遇到存储错误。请先不要关闭或清理页面，试着导出一份备份。'
      );
      return;
    }
    location.reload();
  };

  /// 从备份文件恢复，会覆盖当前所有项目和记录。
  const importData = async (event) => {
    const input = event.target;
    const file = input.files && input.files[0];
    input.value = '';
    if (!file) return;

    let data = null;
    try {
      data = JSON.parse(await file.text());
    } catch (error) {
      alert('这个文件不是 JSON，换一个再试。');
      return;
    }
    if (!data || !Array.isArray(data.projects) || !Array.isArray(data.records)) {
      alert('这个文件里没有「记工」的项目和记录。');
      return;
    }

    const timeOk = (value) => typeof value === 'string' && /^([01]\d|2[0-3]):[0-5]\d$/.test(value);
    // 日期要能原样还原，2026-02-31 这种不认
    const dateOk = (value) =>
      typeof value === 'string' &&
      /^\d{4}-\d{2}-\d{2}$/.test(value) &&
      iso(fromISO(value)) === value;

    // 项目：id 去重，金额和工时必须是有限数
    const seenProjectIds = new Set();
    const nextProjects = [];
    data.projects.forEach((raw, index) => {
      const project = normalizeProject(raw, index);
      if (!Number.isFinite(project.daily) || project.daily < 0) project.daily = 0;
      if (!Number.isFinite(project.normHours) || project.normHours <= 0) {
        project.normHours = DEFAULT_NORM_HOURS;
      }
      if (!Number.isFinite(project.otHours) || project.otHours <= 0) {
        project.otHours = DEFAULT_OT_HOURS;
      }
      let id = project.id;
      let guard = 1;
      while (seenProjectIds.has(id)) {
        id = `${project.id}-${guard}`;
        guard += 1;
      }
      seenProjectIds.add(id);
      nextProjects.push({ ...project, id });
    });
    if (nextProjects.length === 0) {
      alert('这个文件里没有项目，没法导入。');
      return;
    }
    const ids = new Set(nextProjects.map((project) => project.id));
    const firstId = nextProjects[0].id;

    const seenIds = new Set();
    const nextRecords = [];
    let skipped = 0;
    data.records.forEach((raw) => {
      if (!raw || !dateOk(raw.date)) {
        skipped += 1;
        return;
      }
      const status = raw.status === 'rest' || raw.status === 'leave' ? raw.status : 'work';
      const days = status === 'work' ? Math.min(1, Math.max(0, Number(raw.days) || 0)) : 0;
      const rawHalf =
        raw.half === 'am' || raw.half === 'pm'
          ? raw.half
          : raw.note === 'am' || raw.note === 'pm'
            ? raw.note
            : null;
      const projectId = ids.has(raw.projectId) ? raw.projectId : firstId;
      const overtime =
        raw.overtime && timeOk(raw.overtime.start) && timeOk(raw.overtime.end)
          ? { start: raw.overtime.start, end: raw.overtime.end }
          : null;
      const id =
        typeof raw.id === 'string' && raw.id && !seenIds.has(raw.id)
          ? raw.id
          : `r-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
      seenIds.add(id);
      nextRecords.push({
        id,
        projectId,
        date: raw.date,
        status,
        days,
        half: rawHalf,
        // 支账只存在 payments 里；不要留下 record.paid / record.kind 的旧副本。
        kind: '',
        note: '',
        paid: 0,
        overtime,
        daily:
          Number.isFinite(Number(raw.daily)) && Number(raw.daily) > 0 ? Number(raw.daily) : undefined,
        otHourly:
          raw.otHourly === 0 || (Number.isFinite(Number(raw.otHourly)) && Number(raw.otHourly) > 0)
            ? Number(raw.otHourly)
            : undefined,
      });
    });
    if (nextRecords.length === 0) {
      alert('这个文件里没有可用的记录。');
      return;
    }

    // 支账：新版备份直接带 payments；老备份把 records 里的 paid 拆出来
    const seenPaymentIds = new Set();
    const nextPayments = [];
    const pushPayment = (raw, index) => {
      if (!raw || !dateOk(raw.date)) return;
      const amount = Number(raw.amount);
      if (!Number.isFinite(amount) || amount <= 0) return;
      const projectId = ids.has(raw.projectId) ? raw.projectId : firstId;
      let id = typeof raw.id === 'string' && raw.id ? raw.id : `pay-${index}`;
      while (seenPaymentIds.has(id)) id = `${id}-${seenPaymentIds.size}`;
      seenPaymentIds.add(id);
      nextPayments.push({
        id,
        projectId,
        date: raw.date,
        kind: KIND_LABELS[raw.kind] ? raw.kind : 'living',
        amount: round2(amount),
        createdAt: typeof raw.createdAt === 'string' ? raw.createdAt : raw.date,
      });
    };
    if (Array.isArray(data.payments)) {
      data.payments.forEach(pushPayment);
    } else {
      data.records.forEach((raw, index) => {
        if (!raw || !(Number(raw.paid) > 0)) return;
        pushPayment(
          {
            id: `pay-${raw.id || index}`,
            projectId: raw.projectId,
            date: raw.date,
            kind: KIND_LABELS[raw.kind] ? raw.kind : 'living',
            amount: raw.paid,
            createdAt: raw.date,
          },
          index
        );
      });
    }

    const skippedText = skipped > 0 ? `\n（有 ${skipped} 条日期或金额不对，已跳过）` : '';
    if (
      !confirm(
        `导入「${file.name}」？\n会覆盖当前 ${projects.length} 个项目、${records.length} 条记录、${payments.length} 笔支账。\n导入后 30 秒内可以撤销。${skippedText}`
      )
    ) {
      return;
    }

    // 先抓原值，再写撤销快照和正式数据；中途配额满就回滚，别留下半套新数据。
    const previous = {};
    try {
      for (const key of [PROJECTS_KEY, KEY, PAYMENTS_KEY, ACTIVE_KEY, PREIMPORT_KEY]) {
        previous[key] = localStorage.getItem(key);
      }
    } catch (error) {
      alert('无法读取本地存储，导入没有开始。');
      return;
    }
    try {
      localStorage.setItem(PREIMPORT_KEY, JSON.stringify({ projects, records, payments }));
      localStorage.setItem(PROJECTS_KEY, JSON.stringify(nextProjects));
      localStorage.setItem(KEY, JSON.stringify(nextRecords));
      localStorage.setItem(PAYMENTS_KEY, JSON.stringify(nextPayments));
      localStorage.setItem(ACTIVE_KEY, firstId);
    } catch (error) {
      const restored = rollbackStoredValues(
        previous,
        [PROJECTS_KEY, KEY, PAYMENTS_KEY, ACTIVE_KEY],
        PREIMPORT_KEY
      );
      alert(
        restored
          ? '手机存储空间不足或不允许写入，导入没有完成，原来的数据还在。请先导出一份备份。'
          : '导入没有完成，而且回滚时又遇到存储错误。请先不要关闭或清理页面，试着导出一份备份。'
      );
      return;
    }
    location.reload();
  };

  /// 「记一笔」永远按实际时间带上今天的日期（翻到别的月份也一样）。
  const openAdd = (day) =>
    setEditing({
      projectId: activeProject.id,
      date: typeof day === 'string' && day ? day : todayISO(),
    });

  /// 首页「今天」的一键记工。

  /// 批量补记的默认区间：优先用这个月到昨天为止的空档，没有就用最近 7 天。
  const openBatch = () => {
    const today = todayISO();
    const gaps = missingDays(records, activeProject.id, monthKey, today);
    if (gaps.length > 0) {
      const end = gaps[gaps.length - 1];
      const start = (fromISO(end) - fromISO(gaps[0])) / 86400000 > 6 ? dayShift(end, -6) : gaps[0];
      setBatch({ start, end });
    } else {
      setBatch({ start: dayShift(today, -7), end: dayShift(today, -1) });
    }
  };

  /// 批量补记保存：同一项目同一天只留一条。
  const saveBatch = (list) => {
    const before = records;
    if (list.length > 0) {
      // 补记的记录也带上当时的费率快照，改日薪时不会被回头改掉
      const batchRates = projectRates(projects.find((project) => project.id === activeProject.id));
      const stamped = list.map((record) => ({
        ...record,
        daily:
          Number(record.daily) > 0 ? record.daily : batchRates.daily > 0 ? batchRates.daily : undefined,
        otHourly:
          record.otHourly === 0 || Number(record.otHourly) > 0
            ? record.otHourly
            : batchRates.daily > 0
              ? batchRates.otHourly
              : undefined,
      }));
      const keys = new Set(stamped.map((record) => `${record.projectId}|${record.date}`));
      setRecords((prev) => [
        ...prev.filter((record) => !keys.has(`${record.projectId}|${record.date}`)),
        ...stamped,
      ]);
      const [year, month] = list[0].date.split('-').map(Number);
      setCursor({ y: year, m: month - 1 });
    }
    setBatch(null);
    if (list.length > 0) {
      showToast(
        `已补 ${list.length} 天`,
        () => {
          setRecords(before);
          hideToast();
        },
        '撤销',
        8000
      );
    }
  };

  /// 生成当前项目、当前月份的工资单图片。
  /// 按导出面板选的项目和时间，生成一张工资单 / 汇总图片。
  const runImageExport = async ({ projectIds, start, end, label, fields }) => {
    const chosen = projects.filter((project) => projectIds.includes(project.id));
    const sections = [];
    const totals = { days: 0, hours: 0, wage: 0, paid: 0 };
    for (const project of chosen) {
      const rates = projectRates(project);
      const own = records.filter((record) => record.projectId === project.id);
      const picked = own.filter((record) => inRange(record.date, start, end));
      if (picked.length === 0) continue;
      const wage = round2(
        picked.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0)
      );
      const paid = sumPayments(pickPayments(payments, project.id, start, end));
      const days = round2(picked.reduce((sum, record) => sum + (Number(record.days) || 0), 0));
      const hours = round2(
        picked.reduce((sum, record) => sum + overtimeHours(record.overtime), 0)
      );
      const allWage = round2(
        own.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0)
      );
      const allPaid = sumPayments(pickPayments(payments, project.id));
      sections.push({
        name: project.name || '未命名项目',
        days,
        hours,
        wage,
        paid,
        allWage,
        allPaid,
        worked: picked.filter((record) => record.status === 'work').length,
        rested: picked.filter(
          (record) =>
            record.status === 'rest' &&
            !isPaymentOnly(record, paymentsOnDate(payments, project.id, record.date))
        ).length,
      });
      totals.days += days;
      totals.hours += hours;
      totals.wage += wage;
      totals.paid += paid;
    }
    if (sections.length === 0) {
      alert('这段时间没有记录，换一个时间或项目再导出。');
      return false;
    }
    const now = new Date();
    try {
      const blob = await buildStatementImage({
        title: sections.length === 1 ? sections[0].name : `${sections.length} 个项目`,
        subtitle: label,
        fields,
        sections,
        totals: {
          days: round2(totals.days),
          hours: round2(totals.hours),
          wage: round2(totals.wage),
          paid: round2(totals.paid),
        },
        generatedAt: `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`,
      });
      const who =
        sections.length === 1 ? safeFileName(sections[0].name) : `${sections.length}个项目`;
      const result = await saveFile(blob, `记工_${who}_${safeFileName(label)}.png`, 'image/png');
      if (result === 'cancelled') {
        showToast('已取消导出');
        return false;
      }
      showToast('已导出图片');
      return true;
    } catch (e11) {
      showToast('图片没生成出来，再试一次');
      return false;
    }
  };

  const runExport = async ({ projectIds, start, end, label, fields, format }) => {
    const now = new Date();
    const generatedAt =
      `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ` +
      `${pad(now.getHours())}:${pad(now.getMinutes())}`;

    const chosen = projects.filter((project) => projectIds.includes(project.id));

    const sections = [];
    let grandWage = 0;
    let grandPaid = 0;
    let grandPeriodWage = 0;
    let grandPeriodPaid = 0;

    for (const project of chosen) {
      const projectRate = projectRates(project);
      const picked = records
        .filter(
          (record) => record.projectId === project.id && inRange(record.date, start, end)
        )
        .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
      if (picked.length === 0) continue;

      const wage = picked.reduce(
        (sum, record) => sum + recordWage(record, projectRate.daily, projectRate.otHourly),
        0
      );
      const pickedPayments = pickPayments(payments, project.id, start, end);
      const paid = sumPayments(pickedPayments);

      const own = records.filter((record) => record.projectId === project.id);
      // 期初 = 这段时间之前的累计工资 − 累计支账
      const beforeWage = round2(
        own
          .filter((record) => record.date < start)
          .reduce((sum, record) => sum + recordWage(record, projectRate.daily, projectRate.otHourly), 0)
      );
      const beforePaid = sumPayments(pickPayments(payments, project.id, undefined, dayShift(start, -1)));
      const allWage = own.reduce(
        (sum, record) => sum + recordWage(record, projectRate.daily, projectRate.otHourly),
        0
      );
      const allPaid = sumPayments(pickPayments(payments, project.id));
      const balance = round2(allWage - allPaid);
      grandWage += allWage;
      grandPaid += allPaid;
      grandPeriodWage += wage;
      grandPeriodPaid += paid;

      // 这段时间跨了年份，日期就带上年，免得同一天重复看不出是哪年。
      const multiYear = new Set(picked.map((record) => record.date.slice(0, 4))).size > 1;

      const toRow = (record) => {
        const date = fromISO(record.date);
        const hours = overtimeHours(record.overtime);
        const dayPayments = paymentsOnDate(payments, record.projectId, record.date);
        const halfLabel =
          recordHalf(record) === 'am' ? '上午上班' : recordHalf(record) === 'pm' ? '下午上班' : '';
        const noteParts = [];
        if (halfLabel) noteParts.push(halfLabel);
        const paymentKinds = [...new Set(dayPayments.map((item) => kindLabel(item.kind) || '生活费'))];
        if (paymentKinds.length > 0) {
          noteParts.push(paymentKinds.join('、'));
        } else if (recordLiving(record)) {
          noteParts.push(kindLabel(recordKind(record)) || '生活费');
        }
        const note = noteParts.length ? noteParts.join(' · ') : '无';
        return {
          date: `${
            multiYear ? `${date.getFullYear()}年` : ''
          }${date.getMonth() + 1}月${date.getDate()}日`,
          // 只有收款的哪天不写「休息」，状态留空。
          status:
            record.status === 'rest' && isPaymentOnly(record, dayPayments)
              ? '—'
              : record.status === 'work'
                ? '上班'
                : record.status === 'leave'
                  ? '离场'
                  : '休息',
          days: trim(Number(record.days) || 0),
          hours: hours > 0 ? trim(hours) : '',
          overtime: record.overtime
            ? `${record.overtime.start}–${
                record.overtime.end < record.overtime.start ? '次日 ' : ''
              }${record.overtime.end}`
            : '',
          wage: yuan(recordWage(record, projectRate.daily, projectRate.otHourly)),
          note,
          paid: dayPayments.length > 0 ? yuan(sumPayments(dayPayments)) : '',
        };
      };

      // 按月分组，导出的 Word 里一个月一块，各带本月合计
      const monthMap = new Map();
      for (const record of picked) {
        const key = record.date.slice(0, 7);
        if (!monthMap.has(key)) monthMap.set(key, []);
        monthMap.get(key).push(record);
      }
      const monthGroups = [...monthMap.entries()]
        .sort((a, b) => (a[0] < b[0] ? -1 : 1))
        .map(([key, list]) => {
          const [year, monthNumber] = key.split('-').map(Number);
          const mWage = list.reduce(
            (sum, record) => sum + recordWage(record, projectRate.daily, projectRate.otHourly),
            0
          );
          // 自选区间可能从月中开始/结束，月小计不能把区间外的支账算进去。
          const groupStart = start > `${key}-01` ? start : `${key}-01`;
          const groupEnd = end < `${key}-31` ? end : `${key}-31`;
          const mPaid = sumPayments(pickPayments(payments, project.id, groupStart, groupEnd));
          const mDays = list.reduce((sum, record) => sum + (Number(record.days) || 0), 0);
          const mHours = list.reduce(
            (sum, record) => sum + overtimeHours(record.overtime),
            0
          );
          return {
            label: `${year}年${monthNumber}月`,
            rows: list.map(toRow),
            summary: {
              days: trim(round2(mDays)),
              hours: trim(round2(mHours)),
              wage: yuan(mWage),
              paid: yuan(mPaid),
              raw: {
                days: round2(mDays),
                hours: round2(mHours),
                wage: round2(mWage),
                paid: round2(mPaid),
              },
            },
          };
        });

      sections.push({
        project: project.name || '未命名项目',
        periodLabel: label,
        rate: {
          daily: projectRate.daily > 0 ? yuan(projectRate.daily) : '',
          hourly: projectRate.daily > 0 ? hourlyYuan(projectRate.hourly) : '',
          otHourly: projectRate.daily > 0 ? hourlyYuan(projectRate.otHourly) : '',
        },
        rows: picked.map(toRow),
        months: monthGroups,
        month: {
          days: trim(picked.reduce((sum, record) => sum + (Number(record.days) || 0), 0)),
          hours: trim(
            picked.reduce((sum, record) => sum + overtimeHours(record.overtime), 0)
          ),
          wage: yuan(wage),
          paid: yuan(paid),
          worked: picked.filter((record) => record.status === 'work').length,
          rested: picked.filter(
            (record) =>
              record.status === 'rest' &&
              !isPaymentOnly(record, paymentsOnDate(payments, project.id, record.date))
          ).length,
          leaves: picked.filter((record) => record.status === 'leave').length,
        },
        opening: {
          balance: yuan(Math.abs(beforeWage - beforePaid)),
          negative: beforeWage - beforePaid < 0,
        },
        periodDelta: `${round2(wage - paid) >= 0 ? '+' : '−'}${yuan(Math.abs(round2(wage - paid)))}`,
        totals: {
          wage: yuan(allWage),
          paid: yuan(allPaid),
          balance: yuan(Math.abs(balance)),
          balanceLabel: balance >= 0 ? '工资余额' : '超支',
          negative: balance < 0,
        },
      });
    }

    if (sections.length === 0) {
      alert('这段时间没有记录，换一个时间或项目再导出。');
      return false;
    }

    const grandBalance = round2(grandWage - grandPaid);
    const blob = buildWorkDocx({
      title: sections.length === 1 ? sections[0].project : '记工汇总',
      subtitle:
        sections.length === 1 ? `${label} 记工明细` : `${label} · ${sections.length} 个项目`,
      periodWord: /月$/.test(label) ? '本月' : '本期',
      generatedAt,
      iso: now.toISOString(),
      fields,
      sections,
      grand:
        sections.length > 1
          ? {
              periodWage: yuan(grandPeriodWage),
              periodPaid: yuan(grandPeriodPaid),
              wage: yuan(grandWage),
              paid: yuan(grandPaid),
              balance: yuan(Math.abs(grandBalance)),
              balanceLabel: grandBalance >= 0 ? '合计余额' : '超支',
              negative: grandBalance < 0,
            }
          : null,
    });

    const who =
      sections.length === 1 ? safeFileName(sections[0].project) : `${sections.length}个项目`;
    const filename = `记工_${who}_${safeFileName(label)}.docx`;

    try {
      const result = await saveDocx(blob, filename);
      if (result === 'cancelled') {
        showToast('已取消导出');
        return false;
      }
      showToast('已导出 Word 文档');
      return true;
    } catch (error) {
      alert('导出没有成功，请再试一次。');
      return false;
    }
  };

  const inServiceProject = projects.find((project) => project.id === inServiceId) || null;
  // 每次打开工具都落回「在职」的那个项目，避免停在离职项目上
  const bootedRef = useRef(false);
  useEffect(() => {
    if (bootedRef.current) return;
    bootedRef.current = true;
    if (inServiceIds.length > 0 && !inServiceIds.includes(activeId)) setActiveId(inServiceIds[0]);
  }, [inServiceIds, activeId]);

  const projectCount = projects.length;
  const backupDays = backupAt
    ? Math.max(0, Math.floor((Date.now() - backupAt) / 86400000))
    : null;
  const backupLabel =
    backupDays === null ? '还没导出备份' : backupDays === 0 ? '今天导出过' : `${backupDays} 天前导出过`;
  const backupStale = backupDays === null || backupDays > 7;
  const lunarRange = lunarYearRange();
  // 面板开着时锁住底层页面滚动，手指滑动只作用在面板里
  const bodyOverflowRef = useRef('');
  useEffect(() => {
    if (sheetOpen) {
      if (document.body.style.overflow !== 'hidden') {
        bodyOverflowRef.current = document.body.style.overflow;
        document.body.style.overflow = 'hidden';
      }
      return;
    }
    document.body.style.overflow = bodyOverflowRef.current || '';
  }, [sheetOpen]);

  useEffect(() => {
    let snapshot = null;
    try {
      snapshot = JSON.parse(localStorage.getItem(PREIMPORT_KEY));
    } catch (error) {}
    if (!snapshot || !Array.isArray(snapshot.projects)) return undefined;
    setToast({ text: '已从备份导入', label: '撤销', action: undoImport });
    // 用独立定时器：别让 showToast/hideToast 把这个清理掉
    const importTimer = setTimeout(() => {
      setToast(null);
      try {
        localStorage.removeItem(PREIMPORT_KEY);
      } catch (error) {}
    }, 30000);
    return () => clearTimeout(importTimer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (!sheetOpen) return undefined;
    const body = document.body;
    const previous = body.style.overflow;
    body.style.overflow = 'hidden';
    return () => {
      body.style.overflow = previous;
    };
  }, [sheetOpen]);

  /// 进项目时，如果当前翻到的月份在这个项目里没有记录，就跳到它最近有记录的月份。
  const openProject = (id) => {
    const own = records.filter((record) => record.projectId === id);
    const viewing = `${cursor.y}-${pad(cursor.m + 1)}`;
    if (own.length > 0 && !own.some((record) => record.date.slice(0, 7) === viewing)) {
      // 当前月份没这个项目的记录，就跳到它最近有工日的月份。
      const worked = own
        .filter((record) => (Number(record.days) || 0) > 0 || overtimeHours(record.overtime) > 0)
        .map((record) => record.date.slice(0, 7))
        .sort();
      const months = worked.length > 0 ? worked : own.map((record) => record.date.slice(0, 7)).sort();
      const latest = months[months.length - 1];
      if (latest) {
        const [year, month] = latest.split('-').map(Number);
        setCursor({ y: year, m: month - 1 });
      }
    }
    setActiveId(id);
    setTab('work');
  };

  return (
    _jsxs('main', { className: `page${sheetOpen ? ' sheet-open' : ''}`, children: [
      _jsx('div', { className: "view", children: 
        tab === 'work' ? (
        _jsxs(_Fragment, { children: [
          _jsxs('div', { className: "month-nav", children: [
            _jsx('button', { type: "button", className: "month-arrow", 'aria-label': "上个月", onClick: () => shift(-1), children: 
              _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                _jsx('path', { d: "M14.5 5.5 8 12l6.5 6.5"    , fill: "none", stroke: "currentColor", strokeWidth: "2.2", strokeLinecap: "round", strokeLinejoin: "round",} )
              })
            })
            , _jsx('button', { type: "button", className: "month-name", onClick: backToNow, 'aria-label': "回到本月", children: 
              _jsxs(_Fragment, { children: [
                cursor.y, "年"

                , cursor.m + 1, "月"

              ]})
            })
            , _jsx('button', { type: "button", className: "month-arrow", 'aria-label': "下个月", onClick: () => shift(1), children: 
              _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                _jsx('path', { d: "M9.5 5.5 16 12l-6.5 6.5"    , fill: "none", stroke: "currentColor", strokeWidth: "2.2", strokeLinecap: "round", strokeLinejoin: "round",} )
              })
            })
          ]})
          , _jsxs('button', { type: "button", className: "project-line", onClick: () => setDetailProject(activeProject), 'aria-label': "查看项目详情", children: [
            _jsx('span', { className: "project-line-name", children: 
              activeProject.name || '设置项目名称'
            })
            , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
              _jsx('path', { d: "M9 5.5 15.5 12 9 18.5"     , fill: "none", stroke: "currentColor", strokeWidth: "2.2", strokeLinecap: "round", strokeLinejoin: "round",} )
            })
          ]})
          , inServiceProject && inServiceProject.id !== activeProject.id && (
            _jsxs('button', { type: "button", className: "back-inservice", onClick: () => openProject(inServiceProject.id), children: [
              _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                _jsx('path', { d: "M14.5 5.5 8 12l6.5 6.5"    , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
              })
              , `回到在职 · ${splitProjectName(inServiceProject.name).main || '未命名项目'}`
            ]})
          )
          , _jsx('section', { className: "statcard", children: 
            _jsxs('div', { className: "board-stats", children: [
              _jsxs('div', { className: "board-head", children: [
                _jsx('span', { className: "board-label", children: "本月统计"

                })
                , _jsxs('button', { type: "button", className: "board-action", onClick: openBatch, children: [
                  _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                    _jsx('path', { d: "M8 3v3M16 3v3M4 9h16M6 5h12a1 1 0 0 1 1 1v13a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1Z"                        , fill: "none", stroke: "currentColor", strokeWidth: "1.8", strokeLinecap: "round", strokeLinejoin: "round",} )
                  }), "补记"

                ]})
              ]})
              , _jsxs('div', { className: "stats-grid", children: [
                _jsxs('div', { className: "stats-cell", children: [
                  _jsx('span', { className: "stats-label", children: "工日"

                  })
                  , _jsx('b', { className: "stats-value", children: 
                    trim(totalDays)
                  })
                ]})
                , _jsxs('div', { className: "stats-cell", children: [
                  _jsx('span', { className: "stats-label", children: "加班"

                  })
                  , _jsx('b', { className: "stats-value", children: 
                    `${trim(totalHours)} 小时`
                  })
                ]})
                , _jsxs('div', { className: "stats-cell", children: [
                  _jsx('span', { className: "stats-label", children: "工资"

                  })
                  , _jsx('b', { className: "stats-value", children: 
                    yuan(totalWage)
                  })
                ]})
                , _jsxs('div', { className: "stats-cell", children: [
                  _jsx('span', { className: "stats-label", children: "支账"

                  })
                  , _jsx('b', { className: "stats-value pay" , children: 
                    yuan(totalPaid)
                  })
                ]})
              ]})
              , _jsxs('div', { className: "stats-balance", children: [
                _jsx('span', { children: 
                  monthView.label
                })
                , _jsx('b', { children: 
                  yuan(monthView.value)
                })
              ]})
            ]})
          })
          , _jsxs('div', { className: "view-toggle", children: [
            _jsx('button', { type: "button", className: calMode ? '' : 'on', 'aria-pressed': !calMode, onClick: () => chooseView('list'), children: "列表"

            })
            , _jsx('button', { type: "button", className: calMode ? 'on' : '', 'aria-pressed': calMode, onClick: () => chooseView('cal'), children: "月历"

            })
          ]})
          , calMode ? (
            _jsxs('section', { className: "calcard", children: [
              _jsxs('div', { className: "cal-week", children: [
                _jsx('span', { children: "一"

                })
                , _jsx('span', { children: "二"

                })
                , _jsx('span', { children: "三"

                })
                , _jsx('span', { children: "四"

                })
                , _jsx('span', { children: "五"

                })
                , _jsx('span', { children: "六"

                })
                , _jsx('span', { children: "日"

                })
              ]})
              , _jsx('div', { className: "cal-grid", children: 
                calendarCells.map((cell, index) => {
                  if (!cell) return _jsx('span', { className: "cal-pad", 'aria-hidden': "true",}, `pad-${index}` );
                  const record = cell.record;
                  const isToday = cell.key === todayISO();
                  const future = cell.key > todayISO();
                  const dayPayments = paymentsOnDate(payments, activeProject.id, cell.key);
                  const daysValue = record ? Number(record.days) || 0 : 0;
                  const isWorkDay = Boolean(record) && daysValue > 0;
                  const halfDay = isWorkDay && daysValue < 1;
                  const bandTone = isWorkDay ? 'work' : 'off';
                  return (
                    _jsxs('button', {
                      type: "button",
                      className: `cal-day${record ? ` ${bandTone}${halfDay ? (recordHalf(record) === 'pm' ? ' half half-pm' : ' half half-am') : ''}` : ''}${dayPayments.length > 0 ? ' has-pay' : ''}${isToday ? ' today' : ''}${future ? ' future' : ''}`,

                      disabled: future,
                      onClick: () => {
                        if (record) setEditing(record);
                        else if (dayPayments.length > 0) setEditingPayment(dayPayments[0]);
                        else openAdd(cell.key);
                      },
                      'aria-label': `${cell.day}日${
                        record
                          ? '，已记，点开修改'
                          : dayPayments.length > 0
                            ? '，有支账，点开修改'
                            : '，点一下记一笔'
                      }`,
 children: [
                      record ? _jsx('span', { className: `cal-band ${bandTone}`, 'aria-hidden': "true",} ) : null
                      , _jsx('span', { className: "cal-num", children: 
                        cell.day
                      })
                      , dayPayments.length > 0 && _jsx('span', { className: "cal-pay", 'aria-hidden': "true",} )
                    ]}, cell.key)
                  );
                })
              })
            ]})
          ) : (
            _jsxs('section', { className: "board", children: [
              _jsxs('div', { className: "thead", children: [
              _jsx('span', { children: "日期"

              })
              , _jsx('span', { children: "状态"

              })
              , _jsx('span', { className: "num", children: "工日"

              })
              , _jsx('span', { className: "num", children: "加班"

              })
              , _jsx('span', { className: "num", children: "工资"

              })
              , _jsx('span', { className: "num", children: "备注"

              })
            ]})
              , monthRecords.length > 0 ? (
              _jsxs('ul', { className: "rows", children: [
                monthRecords.map((record) => (
                  _jsx('li', { children: 
                    _jsx(Row, {
                      record: record,
                      daily: rates.daily,
                      otHourly: rates.otHourly,
                      dayPayments: paymentsOnDate(payments, record.projectId, record.date),
                      onOpen: () => setEditing(record),}
                    )
                  }, record.id)
                ))
                , onlyPaymentDays.map((item) => (
                  _jsx('li', { children: 
                    _jsxs('button', { type: "button", className: "row pay-row" , onClick: () => setEditingPayment(item), children: [
                      _jsxs('span', { className: "cell-date", children: [
                        fromISO(item.date).getDate(), "日"

                      ]})
                      , _jsx('span', { className: "cell-status", children: 
                        _jsx('span', { className: "badge pay" , children: "支账"

                        })
                      })
                      , _jsx('span', { className: "cell-days", children: "—"})
                      , _jsx('span', { className: "cell-ot", children: "—"})
                      , _jsx('span', { className: "cell-wage pay-money" , children: 
                        `−${yuan(Number(item.amount) || 0)}`
                      })
                      , _jsx('span', { className: "cell-note", children: 
                        kindLabel(item.kind) || '生活费'
                      })
                    ]})
                  }, item.id)
                ))
              ]}, monthKey)
            ) : (
              _jsxs('div', { className: "empty", children: [
                _jsx('span', { className: "empty-icon", 'aria-hidden': "true", children: "📒"

                })
                , _jsx('p', { children: "这个月还没有记录"

                })
                , _jsx('p', { className: "empty-hint", children: 
                  rates.daily > 0
                    ? '点下面的“记一笔”，把上班、半天或休息记上。'
                    : '先点顶部设置项目名称和日薪，再记工，工资会自动算。'
                })
              ]})
            )
            ]})
          )
        ]})
      ) : (
        _jsxs(_Fragment, { children: [
          _jsx(HomeSummary, {
            projects: projects,
            records: records,
            payments: payments,
            yearStart: lunarRange.start,
            yearEnd: lunarRange.end,}
          )
          , _jsxs('div', { className: "cards", children: [
            projects.map((project) => (
              _jsx(SwipeRow, { onDelete: () => askDeleteProject(project), disabled: projects.length <= 1, children: 
                _jsx(ProjectCard, {
                  project: project,
                  records: records,
                  payments: payments,
                  active: inServiceIds.includes(project.id),
                  showState: true,
                  onOpen: () => setDetailProject(project),
                  onMenu: () => setMenuProject(project),}
                )
              }, project.id)
            ))
            , _jsxs('button', { className: "add-project", onClick: () => setEditingProject({ project: null }), children: [
              _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                _jsx('path', { d: "M12 5v14M5 12h14"  , stroke: "currentColor", strokeWidth: "2.2", strokeLinecap: "round", fill: "none",} )
              }), "新建项目"

            ]})
          ]})
          , _jsxs('section', { className: "mine-actions", children: [
            _jsxs('button', { type: "button", className: "mine-row", onClick: () => setLedgerOpen(true), children: [
              _jsx('span', { children: "全部记录"

              })
              , _jsxs('span', { className: "mine-row-extra", children: [
                _jsx('span', { children: 
                  `${records.length} 条`
                })
                , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                  _jsx('path', { d: "M9 6l6 6-6 6"   , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
                })
              ]})
            ]})
            , _jsxs('button', { type: "button", className: "mine-row", onClick: exportData, children: [
              _jsx('span', { children: "备份数据（可恢复）"

              })
              , _jsxs('span', { className: "mine-row-extra", children: [
                _jsx('span', { className: backupStale ? 'stale' : '', children: 
                  backupLabel
                })
                , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                  _jsx('path', { d: "M9 6l6 6-6 6"   , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
                })
              ]})
            ]})
            , _jsxs('button', { type: "button", className: "mine-row", onClick: () => importRef.current && importRef.current.click(), children: [
              _jsx('span', { children: "导入备份文件（JSON）"

              })
              , _jsxs('span', { className: "mine-row-extra", children: [
                _jsx('span', { children: "换机 / 重置后恢复"

                })
                , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children:
                  _jsx('path', { d: "M9 6l6 6-6 6"   , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
                })
              ]})
            ]})
            , _jsxs('button', { type: "button", className: "mine-row", onClick: () => setExporting(true), children: [
              _jsx('span', { children: "导出工资单 / 对账"

              })
              , _jsxs('span', { className: "mine-row-extra", children: [
                _jsx('span', { children: "Word / 图片"

                })
                , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children:
                  _jsx('path', { d: "M9 6l6 6-6 6"   , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
                })
              ]})
            ]})
            , _jsxs('button', { type: "button", className: "mine-row", onClick: () => setAboutOpen(true), children: [
              _jsx('span', { children: "关于"

              })
              , _jsxs('span', { className: "mine-row-extra", children: [
                `v${APP_VERSION}`
                , _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
                  _jsx('path', { d: "M9 6l6 6-6 6"   , fill: "none", stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", strokeLinejoin: "round",} )
                })
              ]})
            ]})
          ]})
        ]})
      )
      }, tab)
      , tab === 'work' && (
        _jsx('div', { className: "bottombar", children: 
          _jsxs('button', { className: "add", onClick: openAdd, children: [
            _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
              _jsx('path', { d: "M12 5v14M5 12h14"  , stroke: "currentColor", strokeWidth: "2.4", strokeLinecap: "round", fill: "none",} )
            }), "记一笔"

          ]})
        })
      )
      , _jsxs('nav', { className: `tabbar${tab === 'mine' ? ' mine' : ''}`, children: [
        _jsx('span', { className: "tab-ind", 'aria-hidden': "true",} )
        , _jsxs('button', { type: "button", className: tab === 'work' ? 'on' : '', 'aria-pressed': tab === 'work', onClick: () => setTab('work'), children: [
          _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
            _jsx('path', { d: "M4 10 12 3.5 20 10v9.5a1 1 0 0 1-1 1h-4.5v-6h-5v6H5a1 1 0 0 1-1-1Z"              , fill: "none", stroke: "currentColor", strokeWidth: "1.9", strokeLinejoin: "round",} )
          }), "记工"

        ]})
        , _jsxs('button', { type: "button", className: tab === 'mine' ? 'on' : '', 'aria-pressed': tab === 'mine', onClick: () => setTab('mine'), children: [
          _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
            _jsx('path', { d: "M12 12.5a4.25 4.25 0 1 0 0-8.5 4.25 4.25 0 0 0 0 8.5ZM4.5 20.5a7.5 7.5 0 0 1 15 0"                    , fill: "none", stroke: "currentColor", strokeWidth: "1.9", strokeLinecap: "round",} )
          }), "我的"

        ]})
      ]})
      , storageError && (
        _jsx('button', { type: "button", className: "storage-alert", onClick: () => setExporting(true), children: "本地保存失败，请立即导出一份备份"

        })
      )
      , toast && (
        _jsxs('div', { className: "undo-toast", role: "status", 'aria-live': "polite", children: [
          _jsx('span', { children: 
            toast.text
          })
          , toast.action && _jsx('button', { type: "button", onClick: toast.action, children: 
            toast.label
          })
        ]})
      )
      , editing && (
        _jsx(Editor, {
          record: editing,
          records: records,
          payments: payments,
          daily: rates.daily,
          otHourly: rates.otHourly,
          onSave: save,
          onDelete: remove,
          onClose: () => setEditing(null),}
        )
      )
      , menuProject && (
        _jsx(ProjectMenu, { project: menuProject, canDelete: projectCount > 1, active: inServiceIds.includes(menuProject.id), onSetActive: () => {
            const target = menuProject;
            setProjects((list) =>
              list.map((item) => (item.id === target.id ? { ...item, status: 'active' } : item))
            );
            setActiveId(target.id);
            setMenuProject(null);
          }, onSetLeft: () => {
            const target = menuProject;
            setProjects((list) =>
              list.map((item) => (item.id === target.id ? { ...item, status: 'left' } : item))
            );
            setMenuProject(null);
          }, onEdit: () => {
            const target = menuProject;
            setMenuProject(null);
            setEditingProject({ project: target });
          }, onDelete: () => askDeleteProject(menuProject), onClose: () => setMenuProject(null),} )
      )
      , editingProject && (
        _jsx(ProjectSheet, { project: editingProject.project, canDelete: projectCount > 1, recordCount: editingProject.project
            ? records.filter((record) => record.projectId === editingProject.project.id).length
            : 0, onSave: saveProject, onDelete: deleteProject, onClose: () => setEditingProject(null),} )
      )
      , editingPayment && (
        _jsx(PaymentSheet, {
          payment: editingPayment,
          onSave: (next) => {
            setPayments((list) => [
              ...list.filter((item) => item.id !== next.id),
              { ...next, id: next.id || `pay-${Date.now().toString(36)}` },
            ]);
            setEditingPayment(null);
          },
          onDelete: () => {
            if (!confirm('删除这笔支账？')) return;
            setPayments((list) => list.filter((item) => item.id !== editingPayment.id));
            setEditingPayment(null);
          },
          onClose: () => setEditingPayment(null),}
        )
      )
      , ledgerOpen && (
        _jsx(LedgerSheet, {
          projects: projects,
          records: records,
          payments: payments,
          onClose: () => setLedgerOpen(false),}
        )
      )
      , exporting && (
        _jsx(ExportSheet, {
          projects: projects,
          records: records,
          defaultProjectId: activeProject.id,
          defaultMonth: monthKey,
          autoBackupAt: autoBackupAt,
          onExport: runExport,
          onExportData: exportData,
          onImport: () => importRef.current && importRef.current.click(),
          onRestoreAuto: restoreAutoBackup,
          onExportImage: runImageExport,
          onClose: () => setExporting(false),}
        )
      )
      , detailProject && (
        _jsx(ProjectDetailSheet, { project: detailProject, records: records, payments: payments, onPaymentsChange: setPayments, active: inServiceIds.includes(detailProject.id), onEdit: () => {
            const target = detailProject;
            setDetailProject(null);
            setEditingProject({ project: target });
          }, onOpenWork: () => {
            const target = detailProject;
            setDetailProject(null);
            openProject(target.id);
          }, onClose: () => setDetailProject(null),} )
      )
      , aboutOpen && (
        _jsx(AboutSheet, { onClose: () => setAboutOpen(false),} )
      )
      , batch && (
        _jsx(BatchSheet, { projectId: activeProject.id, projectName: activeProject.name, defaultStart: batch.start, defaultEnd: batch.end, records: records, payments: payments, onSave: saveBatch, onClose: () => setBatch(null),} )
      )
      , _jsx('input', { ref: importRef, type: "file", accept: ".json,application/json", hidden: true, onChange: importData,} )
      , booting && _jsx(Splash, { version: APP_VERSION, onDone: () => setBooting(false),} )
    ]})
  );
}

/// 本年度汇总：所有项目按农历年合计应得、支账和余额（「我的」页顶部用）。
function yearBalanceValues(projects, records, payments, yearStart, yearEnd) {
  let wage = 0;
  let paid = 0;
  for (const project of projects) {
    const rates = projectRates(project);
    const own = records.filter(
      (record) =>
        record.projectId === project.id && record.date >= yearStart && record.date <= yearEnd
    );
    wage += own.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0);
    paid += sumPayments(pickPayments(payments, project.id, yearStart, yearEnd));
  }
  const totalWage = round2(wage);
  const totalPaid = round2(paid);
  // 应得 = 本年度工资 − 支账（已发的生活费）。
  const balance = round2(totalWage - totalPaid);
  return { totalWage, totalPaid, balance, shownValue: Math.abs(balance) };
}

/// 一个项目卡的余额展示值：负余额显示超支金额（绝对值），和卡片口径一致。
function projectBalanceValue(project, records, payments) {
  const rates = projectRates(project);
  const own = records.filter((record) => record.projectId === project.id);
  const allWage = own.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0);
  const allPaid = sumPayments(pickPayments(payments, project.id));
  return balanceView(allWage, allPaid, '').value;
}

/// 首页顶部：所有项目按农历年算的应得总金额。
function HomeSummary({ projects, records, payments, yearStart, yearEnd }) {
  const { totalWage, totalPaid, balance, shownValue } = yearBalanceValues(
    projects,
    records,
    payments,
    yearStart,
    yearEnd
  );
  const negative = balance < 0;
  const animatedValue = useAnimatedNumber(shownValue, 'homesum');
  const shownText = moneyFmt.format(animatedValue);
  const shownSize = Math.min(60, Math.floor(535 / Math.max(shownText.length, 1)));

  return (
    _jsxs('section', { className: "summary homesum" , children: [
      _jsx('p', { className: "summary-label", children: 
        negative ? '本年度超支' : '本年度总应得余额'
      })
      , _jsx('div', { className: "summary-number", children: 
        _jsxs('b', { style: { fontSize: `min(14vw, ${shownSize}px)` }, children: [
          _jsx('span', { className: "cur", children: "¥"

          })
          , shownText
          , _jsx('span', { className: "unit", children: "元"

          })
        ]})
      })
      , _jsx('p', { className: "homesum-split", children: 
        `${projects.length} 个项目 · 总工资 ¥${moneyFmt.format(totalWage)} · 支账 ¥${moneyFmt.format(
          totalPaid
        )}`
      })
    ]})
  );
}

/// 数字变化时从当前值缓动到目标值，用来做余额的滚动动画。
/// 上次在「我的」里显示过的金额，按 key 记住。
/// 切回来时如果金额变了，就从旧值滚到新值；没变就直接显示。
const lastShownAmounts = new Map();

/// 启动时先按当前数据把「我的」页的基准金额记下来。
/// 这样即使启动后没点过「我的」，先记一笔再切过去也能从旧值滚动到新值；
/// 否则第一次进入「我的」时没有旧值可比，数据会直接跳出来、不播动画。
function seedMineAmounts(data) {
  const { start, end } = lunarYearRange();
  const projects = data.projects || [];
  const records = data.records || [];
  const payments = data.payments || [];
  lastShownAmounts.set(
    'homesum',
    yearBalanceValues(projects, records, payments, start, end).shownValue
  );
  projects.forEach((project) => {
    lastShownAmounts.set(`card-${project.id}`, projectBalanceValue(project, records, payments));
  });
}
seedMineAmounts(BOOT);

function useAnimatedNumber(target, key, duration = 900) {
  const previous = key ? lastShownAmounts.get(key) : undefined;
  const [display, setDisplay] = useState(
    previous !== undefined && previous !== target ? previous : target
  );
  const current = useRef(display);

  useEffect(() => {
    const from = current.current;
    let finished = false;

    // 只有真正滚完（或者本来就不用滚）才更新基准；
    // 中途被打断就把基准留在旧值，下次进来重新滚一遍
    const settle = (value) => {
      current.current = value;
      setDisplay(value);
      if (key) lastShownAmounts.set(key, value);
    };

    if (from === target) {
      settle(target);
      return undefined;
    }

    const start = performance.now();
    let raf = 0;
    const tick = (now) => {
      const t = Math.min(1, (now - start) / duration);
      // easeInOutCubic：起步和收尾都轻，不会一下子窜出去
      const eased = t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2;
      current.current = from + (target - from) * eased;
      setDisplay(current.current);
      if (t < 1) {
        raf = requestAnimationFrame(tick);
      } else {
        finished = true;
        settle(target);
      }
    };
    raf = requestAnimationFrame(tick);
    return () => {
      cancelAnimationFrame(raf);
      if (!finished && key) lastShownAmounts.set(key, from);
    };
  }, [target, duration, key]);

  return display;
}

/// 开屏结束后，把状态栏颜色还给页面（网页版 index.html 里会临时改成墨绿）。
function restoreThemeColor() {
  const backup = window.__themeBackup;
  if (!Array.isArray(backup)) return;
  backup.forEach(([meta, value]) => {
    if (meta && value !== null && meta.isConnected) meta.setAttribute('content', value);
  });
  window.__themeBackup = null;
}

/// 开屏：图标、名称、版本，约 1.5 秒后淡出到首页。
function Splash({ version, onDone }) {
  const [leaving, setLeaving] = useState(false);

  useEffect(() => {
    const fade = setTimeout(() => setLeaving(true), 1050);
    const done = setTimeout(onDone, 1500);
    return () => {
      clearTimeout(fade);
      clearTimeout(done);
    };
  }, [onDone]);

  return (
    _jsxs('div', { className: `splash${leaving ? ' leaving' : ''}`, onClick: onDone, role: "presentation", children: [
      _jsx('span', { className: "splash-mark", 'aria-hidden': "true", children: "📒"

      })
      , _jsx('p', { className: "splash-name", children: "记工"

      })
      , _jsx('p', { className: "splash-version", children: 
        `v${version}`
      })
    ]})
  );
}

/// 长按（约 450ms）触发菜单；按在按钮上、或者手指滑动时不触发。
function useLongPress(onLongPress, delay = 450) {
  const timer = useRef(null);
  const origin = useRef(null);
  const suppressed = useRef(false);

  const clear = () => {
    if (timer.current) {
      clearTimeout(timer.current);
      timer.current = null;
    }
  };

  useEffect(() => clear, []);

  if (!onLongPress) return { suppressed, pressProps: {} };

  const pressProps = {
    onPointerDown: (event) => {
      if (event.target.closest('button')) return;
      suppressed.current = false;
      origin.current = { x: event.clientX, y: event.clientY };
      clear();
      timer.current = setTimeout(() => {
        timer.current = null;
        suppressed.current = true;
        onLongPress();
      }, delay);
    },
    onPointerMove: (event) => {
      if (!timer.current || !origin.current) return;
      const dx = event.clientX - origin.current.x;
      const dy = event.clientY - origin.current.y;
      if (Math.hypot(dx, dy) > 10) clear();
    },
    onPointerUp: clear,
    onPointerCancel: clear,
    onPointerLeave: clear,
    onContextMenu: (event) => {
      event.preventDefault();
      suppressed.current = true;
      onLongPress();
    },
  };

  return { suppressed, pressProps };
}

/// 首页项目卡：左右滑动露出删除。
function SwipeRow({ children, onDelete, disabled }) {
  const [dx, setDx] = useState(0);
  const [dragging, setDragging] = useState(false);
  const start = useRef(null);
  const moved = useRef(false);
  const opened = useRef(0);

  const down = (event) => {
    if (disabled) return;
    if (event.target.closest('button')) return;
    start.current = { x: event.clientX, y: event.clientY, base: opened.current * 92 };
    moved.current = false;
  };
  const move = (event) => {
    if (!start.current) return;
    const mx = event.clientX - start.current.x;
    const my = event.clientY - start.current.y;
    if (!moved.current) {
      if (Math.abs(mx) < 12 || Math.abs(mx) < Math.abs(my)) return;
      moved.current = true;
      setDragging(true);
    }
    setDx(Math.max(-120, Math.min(120, start.current.base + mx)));
  };
  const up = () => {
    if (!start.current) return;
    start.current = null;
    if (!moved.current) return;
    const next = dx > 56 ? 1 : dx < -56 ? -1 : 0;
    opened.current = next;
    setDx(next * 92);
    setDragging(false);
  };
  const clickCapture = (event) => {
    if (event.target.closest('.swipe-del')) return;
    if (moved.current) {
      event.stopPropagation();
      event.preventDefault();
      moved.current = false;
      return;
    }
    if (opened.current !== 0) {
      event.stopPropagation();
      event.preventDefault();
      opened.current = 0;
      setDx(0);
    }
  };

  return (
    _jsxs('div', { className: `swipe-row${dx !== 0 || dragging ? ' swiping' : ''}`, onPointerDown: down, onPointerMove: move, onPointerUp: up, onPointerCancel: up, onPointerLeave: up, onClickCapture: clickCapture, children: [
      _jsxs('button', { type: "button", className: "swipe-del", onClick: onDelete, 'aria-hidden': dx === 0 ? "true" : undefined, tabIndex: dx === 0 ? -1 : undefined, children: [
        _jsx('span', { children: "删除"

        })
        , _jsx('span', { children: "删除"

        })
      ]})
      , _jsx('div', { className: `swipe-content${dragging ? ' dragging' : ''}`, style: { transform: `translateX(${dx}px)` }, children: 
        children
      })
    ]})
  );
}

function ProjectCard({ project, records, payments, onOpen, onEdit, onMenu, active, showState }) {
  const { suppressed, pressProps } = useLongPress(onMenu);

  const rates = projectRates(project);
  const own = useMemo(
    () => records.filter((record) => record.projectId === project.id),
    [records, project.id]
  );

  const { main, sub } = splitProjectName(project.name);
  const allWage = own.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0);
  const allPaid = sumPayments(pickPayments(payments, project.id));
  const balance = round2(allWage - allPaid);
  // 余额为负时不再显示「多付工资」，改为显示这段时间的支账（已发）总额。
  const cardView = balanceView(allWage, allPaid, '应得工资余额');
  const targetBalance = cardView.value;
  const animatedBalance = useAnimatedNumber(targetBalance, `card-${project.id}`);
  const displayText = moneyFmt.format(animatedBalance);
  const targetText = moneyFmt.format(targetBalance);
  const displaySize = Math.min(60, Math.floor(535 / Math.max(targetText.length, 1)));

  return (
    _jsxs('article', { className: `summary card${onOpen ? ' openable' : ''}`, ...pressProps, onClick: () => {
        if (suppressed.current) {
          suppressed.current = false;
          return;
        }
        if (onOpen) onOpen();
      }, children: [
      showState && (
        _jsx('span', { className: `project-state corner${active ? ' on' : ''}`, children: 
          active ? '在职' : '离职'
        })
      )
      , _jsxs('div', { className: `project-block${project.name ? '' : ' unset'}`, children: [
        _jsx('span', { className: "name", children: 
          project.name ? main : '设置项目名称'
        })
        , sub && _jsx('span', { className: "sub", children: 
          sub
        })
      ]})
      , _jsx('div', { className: "summary-divider", 'aria-hidden': "true",} )
      , _jsx('p', { className: "summary-label", children: 
        cardView.label
      })
      , _jsx('div', { className: "summary-number", children: 
        _jsxs('b', { style: { fontSize: `min(14vw, ${displaySize}px)` }, children: [
          _jsx('span', { className: "cur", children: "¥"

          })
          , displayText
          , _jsx('span', { className: "unit", children: "元"

          })
        ]})
      })
    ]})
  );
}

function Row({ record, daily, otHourly, dayPayments, onOpen }) {
  const date = fromISO(record.date);
  const isWork = record.status === 'work';
  const isLeave = record.status === 'leave';
  const dayList = dayPayments || [];
  const isPayment = dayList.length > 0 && (Number(record.days) || 0) === 0 && overtimeHours(record.overtime) === 0;
  const half = recordHalf(record);
  const noteParts = [];
  if (half === 'am') noteParts.push('上午上班');
  if (half === 'pm') noteParts.push('下午上班');
  if (dayList.length > 0) {
    noteParts.push(kindLabel(dayList[0].kind) || '生活费');
  }
  const note = noteParts.length ? noteParts.join(' · ') : '无';
  const paid = sumPayments(dayList);
  const hours = overtimeHours(record.overtime);

  return (
    _jsxs('button', { className: "row", onClick: onOpen, children: [
      _jsxs('span', { className: "cell-date", children: [
        date.getDate(), "日"

      ]})
      , _jsx('span', { className: "cell-status", children: 
        _jsx('span', { className: `badge ${isWork ? 'work' : isLeave ? 'leave' : 'rest'}`, children: 
          isWork ? '上班' : isLeave ? '离场' : isPayment && !(Number(record.days) > 0) ? '—' : '休息'
        })
      })
      , _jsx('span', { className: "cell-days", children: 
        trim(Number(record.days) || 0)
      })
      , _jsx('span', { className: `cell-ot${hours > 0 ? ' on' : ''}`, children: 
        hours > 0 ? `${trim(hours)}h` : '—'
      })
      , _jsx('span', { className: "cell-wage", children: 
        yuan(recordWage(record, daily, otHourly))
      })
      , _jsxs('span', { className: "cell-note", children: [
        note === '无' ? '' : note
        , isPayment && paid > 0 && _jsxs('small', { children: ["¥"

          , amountFmt.format(paid)
        ]})
      ]})
    ]})
  );
}

function Editor({ record, records, payments, daily, otHourly, onSave, onDelete, onClose }) {
  const isNew = !record.id;
  const initialShift =
    record.status === 'rest' || record.status === 'leave'
      ? 'rest'
      : record.days === 0.5
        ? recordHalf(record) === 'pm' ? 'pm' : 'am'
        : 'full';
  const [date, setDate] = useState(record.date || todayISO());
  const [shift, setShift] = useState(initialShift);
  const existingPayment =
    (payments || []).find(
      (item) => item.projectId === record.projectId && item.date === record.date
    ) || null;
  const [note, setNote] = useState(existingPayment ? existingPayment.kind : '');
  const status = shift === 'rest' ? 'rest' : 'work';
  const days = shift === 'full' ? 1 : shift === 'am' || shift === 'pm' ? 0.5 : 0;
  const shiftLabel =
    shift === 'am' ? '半天（上午）' : shift === 'pm' ? '半天（下午）' : shift === 'rest' ? '休息' : '整天';
  const [paidText, setPaidText] = useState(
    existingPayment && Number(existingPayment.amount) > 0 ? String(existingPayment.amount) : ''
  );
  const [overtime, setOvertime] = useState(Boolean(record.overtime && record.overtime.start));
  const [start, setStart] = useState(record.overtime && record.overtime.start ? record.overtime.start : '18:00');
  const [end, setEnd] = useState(record.overtime && record.overtime.end ? record.overtime.end : '20:00');
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  /// 新建时提示：这个月在这天之前，还有哪几天没记。
  const safeDate = typeof date === 'string' && date ? date : todayISO();
  const missingDays = useMemo(() => {
    if (!isNew) return [];
    const [year, month, day] = safeDate.split('-').map(Number);
    if (!year || !month || !day) return [];
    const prefix = `${year}-${pad(month)}-`;
    const taken = new Set(
      records
        .filter((item) => item.projectId === record.projectId && item.date.startsWith(prefix))
        .map((item) => item.date)
    );
    const today = todayISO();
    const list = [];
    for (let index = 1; index < day; index += 1) {
      const key = `${prefix}${pad(index)}`;
      // 只提示已经过去的日子，选到未来的日期时不要把还没到的算成漏记。
      if (key < today && !taken.has(key)) list.push(key);
    }
    return list;
  }, [safeDate, records, record.projectId, isNew]);

  const isPayment = Boolean(note);
  const paid = Math.max(0, Number(paidText) || 0);
  const hours = overtime ? overtimeHours({ start, end }) : 0;
  // 编辑旧记录：用这条记录当时的费率预览，别拿现在的日薪糊弄自己
  const previewDaily =
    Number.isFinite(Number(record.daily)) && record.daily !== undefined ? Number(record.daily) : daily;
  const previewOt =
    record.otHourly === 0 || (Number.isFinite(Number(record.otHourly)) && Number(record.otHourly) > 0)
      ? Number(record.otHourly)
      : otHourly;
  const wage = days * previewDaily + hours * previewOt;
  const overtimeIssue =
    !overtime ? '' : hours > 16 ? 'over' : hours === 0 ? 'zero' : '';
  const valid =
    Boolean(date) &&
    (!overtime || (Boolean(start) && Boolean(end))) &&
    overtimeIssue !== 'zero' &&
    (!isPayment || paid > 0);
  const collision = records.find(
    (item) =>
      item.projectId === record.projectId && item.date === date && item.id !== record.id
  );

  // 这个项目现在的未结余额：累计工资 − 累计支账
  const projectBalance = useMemo(() => {
    const own = records.filter((item) => item.projectId === record.projectId);
    const wageSum = own.reduce((sum, item) => sum + recordWage(item, daily, otHourly), 0);
    const paidSum = sumPayments(pickPayments(payments, record.projectId));
    return round2(wageSum - paidSum);
  }, [records, payments, record.projectId, daily, otHourly]);

  const changeNote = (next) => {
    setNote(next);
    if (!next) {
      setPaidText('');
      return;
    }
    // 结清工资：默认把当前余额填进去，省得自己算
    if (next === 'settle') {
      if (!(Number(paidText) > 0)) setPaidText(projectBalance > 0 ? String(projectBalance) : '');
      return;
    }
    // 从「结清工资」换成别的类型时把金额清掉，免得把余额记成借支
    if (note === 'settle') setPaidText('');
  };

  const submit = (event) => {
    event.preventDefault();
    if (!valid) return;
    if (overtimeIssue === 'over' && !confirm(`加班 ${trim(hours)} 小时，是不是把时间填反了？继续保存？`)) {
      return;
    }
    if (collision && !confirm('这一天已有记录，保存会覆盖原来那条。继续？')) return;
    onSave(
      {
        id: record.id || `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        projectId: record.projectId,
        date,
        status,
        days,
        half: shift === 'am' || shift === 'pm' ? shift : null,
        daily: record.daily,
        otHourly: record.otHourly,
        overtime: overtime ? { start, end } : null,
      },
      isPayment && paid > 0
        ? {
            id: existingPayment ? existingPayment.id : '',
            projectId: record.projectId,
            date,
            kind: note,
            amount: round2(paid),
          }
        : null,
      existingPayment && !(isPayment && paid > 0) ? existingPayment.id : null
    );
  };

  const askDelete = () => {
    if (confirm('删除这条记录？')) onDelete(record.id);
  };

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('form', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, onSubmit: submit, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "取消"

          })
          , _jsx('strong', { children: 
            isNew ? '记一笔' : '编辑记录'
          })
          , _jsx('button', { type: "submit", className: "link strong" , disabled: !valid, children: "保存"

          })
        ]})
        , missingDays.length > 0 && (
          _jsx('p', { className: "sheet-note", children: 
            `前面还有 ${missingDays.length} 天没记：${describeMissingDays(missingDays)}`
          })
        )
        , overtimeIssue === 'zero' && (
          _jsx('p', { className: "sheet-note", children: "加班时长为 0，请检查时段或关掉「加班」。"

          })
        )
        , _jsxs('div', { className: "group", children: [
          _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "日期"

            })
            , _jsx('input', { type: "date", value: date, max: todayISO(), onChange: (event) => setDate(event.target.value), required: true,} )
          ]})
          , _jsxs('div', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "出勤"

            })
            , _jsxs('span', { className: `select-wrap ${status}`, children: [
              _jsx('span', { className: "select-value", children: 
                shiftLabel
              })
              , _jsxs('select', { 'aria-label': "出勤", value: shift, onChange: (event) => setShift(event.target.value), children: [
                _jsx('option', { value: "full", children: "整天"

                })
                , _jsx('option', { value: "am", children: "半天（上午）"

                })
                , _jsx('option', { value: "pm", children: "半天（下午）"

                })
                , _jsx('option', { value: "rest", children: "休息"

                })
              ]})
            ]})
          ]})
          , _jsxs('div', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "记账"

            })
            , _jsxs('span', { className: "select-wrap note" , children: [
              _jsx('span', { className: "select-value", children: 
                kindLabel(note) || '无'
              })
              , _jsxs('select', { 'aria-label': "记账", value: note, onChange: (event) => changeNote(event.target.value), children: [
                _jsx('option', { value: "", children: "无"

                })
                , _jsx('option', { value: "living", children: "生活费"

                })
                , _jsx('option', { value: "loan", children: "借支"

                })
                , _jsx('option', { value: "fine", children: "罚款扣款"

                })
                , _jsx('option', { value: "settle", children: "结清工资"

                })
              ]})
            ]})
          ]})
          , isPayment && (
            _jsxs('label', { className: "field", children: [
              _jsx('span', { className: "field-label", children: "金额"

              })
              , _jsx('input', { type: "number", inputMode: "decimal", min: "0", step: "0.01", value: paidText, onChange: (event) => setPaidText(event.target.value), placeholder: "0",} )
              , _jsx('span', { className: "unit", children: "元"

              })
            ]})
          )
        ]})
        , collision && (
          _jsx('p', { className: "caption warn" , children: "这一天已有记录，保存会覆盖原来那条。"

          })
        )
        , _jsxs('div', { className: "group", children: [
          _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "加班"

            })
            , _jsx('span', { className: "switch", children: 
              _jsx('input', { type: "checkbox", checked: overtime, onChange: (event) => setOvertime(event.target.checked),} )
            })
          ]})
          , overtime && (
            _jsxs(_Fragment, { children: [
              _jsxs('label', { className: "field", children: [
                _jsx('span', { className: "field-label", children: "开始"

                })
                , _jsx('input', { type: "time", value: start, onChange: (event) => setStart(event.target.value), required: true,} )
              ]})
              , _jsxs('label', { className: "field", children: [
                _jsx('span', { className: "field-label", children: "结束"

                })
                , _jsx('input', { type: "time", value: end, onChange: (event) => setEnd(event.target.value), required: true,} )
              ]})
              , _jsxs('div', { className: "field", children: [
                _jsx('span', { className: "field-label", children: "小时数"

                })
                , _jsxs('span', { className: "field-value", children: [
                  trim(hours)
                  , " 小时"
                ]})
              ]})
            ]})
          )
        ]})
        , _jsxs('div', { className: "wage-preview", children: [
          _jsxs('div', { className: "wage-copy", children: [
            _jsx('span', { children: "本条工资"

            })
            , _jsxs('small', { children: ["日薪 ¥"

              , amountFmt.format(previewDaily)
              , " · 加班时薪 "
              , hourlyYuan(previewOt)
            ]})
            , isPayment && (
              _jsxs('small', { className: "pay-line", children: ["另记支账 ¥"

                , amountFmt.format(paid)
              ]})
            )
          ]})
          , _jsx('b', { children: 
            yuan(wage)
          })
        ]})
        , _jsx('p', { className: "caption", children: "整天记 1 个工日，半天记 0.5 个工日，休息记 0。生活费、借支、罚款和结清工资都要填金额，算支账，不占工日。"

        })
        , !isNew && (
          _jsx('button', { type: "button", className: "remove", onClick: askDelete, children: "删除这条"

          })
        )
      ]})
    })
  );
}

function ProjectSheet({ project, canDelete, recordCount, onSave, onDelete, onClose }) {
  const isNew = !project;
  const [name, setName] = useState(project ? project.name : '');
  const [dailyText, setDailyText] = useState(project && project.daily > 0 ? String(project.daily) : '');
  const [normText, setNormText] = useState(
    project ? String(project.normHours) : String(DEFAULT_NORM_HOURS)
  );
  const [otText, setOtText] = useState(project ? String(project.otHours) : String(DEFAULT_OT_HOURS));
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  const dailyValue = dailyText.trim() === '' ? 0 : Number(dailyText);
  const normValue = normText.trim() === '' ? DEFAULT_NORM_HOURS : Number(normText);
  const otValue = otText.trim() === '' ? DEFAULT_OT_HOURS : Number(otText);
  const valid =
    Number.isFinite(dailyValue) &&
    dailyValue >= 0 &&
    Number.isFinite(normValue) &&
    normValue > 0 &&
    normValue <= 24 &&
    Number.isFinite(otValue) &&
    otValue > 0 &&
    otValue <= 24;
  const hourly = round2(Math.max(0, dailyValue) / (normValue > 0 ? normValue : DEFAULT_NORM_HOURS));
  const otHourly = round2(Math.max(0, dailyValue) / (otValue > 0 ? otValue : DEFAULT_OT_HOURS));

  const submit = (event) => {
    event.preventDefault();
    if (!valid) return;
    if (dailyValue <= 0 && recordCount > 0) {
      if (!confirm(`日薪是 0，「${project ? project.name || '这个项目' : '这个项目'}」以后新记的工工资会是 0（旧记录不受影响）。还要保存吗？`)) {
        return;
      }
    }
    onSave({
      id: project ? project.id : null,
      name: name.trim(),
      daily: dailyValue,
      normHours: normValue,
      otHours: otValue,
    });
  };

  const askDelete = () => {
    if (confirm('删除这个项目和它的全部记录？删了就找不回来了。')) onDelete(project);
  };

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('form', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, onSubmit: submit, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "取消"

          })
          , _jsx('strong', { children: 
            isNew ? '新建项目' : '项目设置'
          })
          , _jsx('button', { type: "submit", className: "link strong" , disabled: !valid, children: "保存"

          })
        ]})
        , _jsxs('div', { className: "group", children: [
          _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "项目"

            })
            , _jsx('input', { type: "text", value: name, onChange: (event) => setName(event.target.value), placeholder: "例如：××工地", maxLength: 80,} )
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "日薪"

            })
            , _jsx('input', { type: "number", inputMode: "decimal", min: "0", step: "0.01", value: dailyText, onChange: (event) => setDailyText(event.target.value), placeholder: "0",} )
            , _jsx('span', { className: "unit", children: "元/天"

            })
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "正常工时"

            })
            , _jsx('input', { type: "number", inputMode: "decimal", min: "1", max: "24", step: "0.5", value: normText, onChange: (event) => setNormText(event.target.value),} )
            , _jsx('span', { className: "unit", children: "小时/天"

            })
          ]})
          , _jsxs('div', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "时薪"

            })
            , _jsx('span', { className: "field-value", children: 
              `${hourlyYuan(hourly)} 元/时`
            })
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "加班折算"

            })
            , _jsx('input', { type: "number", inputMode: "decimal", min: "1", max: "24", step: "0.5", value: otText, onChange: (event) => setOtText(event.target.value),} )
            , _jsx('span', { className: "unit", children: "小时/工"

            })
          ]})
          , _jsxs('div', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "加班时薪"

            })
            , _jsx('span', { className: "field-value", children: 
              `${hourlyYuan(otHourly)} 元/时`
            })
          ]})
        ]})
        , _jsx('p', { className: "caption", children: 
          `时薪 = 日薪 ÷ 正常工时（${trim(normValue)} 小时），加班时薪 = 日薪 ÷ 加班折算（${trim(
            otValue
          )} 小时，加班 ${trim(otValue)} 小时算一个工日）。时薪和加班时薪显示时四舍五入取整，实际计算仍按精确到分的时薪。改日薪或这两个小时数只影响以后新记的工；已经记过的按当时的日薪算，不会变。`
        })
        , !isNew && canDelete && (
          _jsx('button', { type: "button", className: "remove", onClick: askDelete, children: "删除项目"

          })
        )
      ]})
    })
  );
}

function ExportSheet({
  projects,
  records,
  defaultProjectId,
  defaultMonth,
  autoBackupAt,
  onRestoreAuto,
  onExport,
  onExportData,
  onImport,
  onExportImage,
  onClose,
}) {
  const activeProject =
    projects.find((project) => project.id === defaultProjectId) || projects[0];
  const activeName = activeProject ? activeProject.name || '未命名项目' : '当前项目';

  const [who, setWho] = useState('current');
  const [picked, setPicked] = useState([defaultProjectId]);
  const [period, setPeriod] = useState('pick');
  const [month, setMonth] = useState(defaultMonth);
  const [from, setFrom] = useState('');
  const [to, setTo] = useState('');
  const [activeEnd, setActiveEnd] = useState('from');
  const [calMonth, setCalMonth] = useState('');
  const [format, setFormat] = useState('docx');
  const [fields, setFields] = useState({
    days: true,
    overtime: true,
    wage: true,
    paid: true,
    balance: true,
    note: true,
  });
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  // 当前：当前项目 + 当前月份；全部：当前项目 + 全部时间；自选：项目和时间都自己挑。
  const chosenIds = who === 'pick' ? picked : [defaultProjectId];
  const chosenKey = chosenIds.join('|');

  /// 选中的项目里，哪些日子真有记录——只有这些日子能选。
  const dateSet = useMemo(() => {
    const ids = new Set(chosenKey.split('|'));
    const set = new Set();
    records.forEach((record) => {
      if (ids.has(record.projectId)) set.add(record.date);
    });
    return set;
  }, [records, chosenKey]);

  const dateKeys = useMemo(() => [...dateSet].sort(), [dateSet]);
  const monthsWithRecords = useMemo(
    () => [...new Set(dateKeys.map((date) => date.slice(0, 7)))].sort(),
    [dateKeys]
  );

  const firstDate = dateKeys[0] || '';
  const lastDate = dateKeys[dateKeys.length - 1] || '';
  // 自定义默认先框住当前看的那一个月；那个月没记录就用全部范围。
  const monthDates = dateKeys.filter((date) => date.slice(0, 7) === defaultMonth);
  const defaultFrom = monthDates[0] || firstDate;
  const defaultTo = monthDates[monthDates.length - 1] || lastDate;
  // 换项目后原来的起止可能已经没有记录，这时退回默认范围。
  const fromValue = dateSet.has(from) ? from : defaultFrom;
  const toValue = dateSet.has(to) ? to : defaultTo;
  const rangeLo = fromValue && toValue && fromValue > toValue ? toValue : fromValue;
  const rangeHi = fromValue && toValue && fromValue > toValue ? fromValue : toValue;

  // 「全部」按当前查看项目的首末记录标出时间跨度。
  const ownDates = useMemo(
    () =>
      records
        .filter((record) => record.projectId === defaultProjectId)
        .map((record) => record.date)
        .sort(),
    [records, defaultProjectId]
  );
  const spanLabel = ownDates.length
    ? `${dateLabel(ownDates[0])}${
        ownDates[ownDates.length - 1] !== ownDates[0]
          ? `–${dateLabel(ownDates[ownDates.length - 1])}`
          : ''
      }`
    : '全部时间';

  // 自选「全部时间」时，用所选项目的首末记录标出跨度。
  const chosenSpanDates = useMemo(
    () =>
      records
        .filter((record) => chosenIds.includes(record.projectId))
        .map((record) => record.date)
        .sort(),
    [records, chosenKey]
  );
  const chosenSpan =
    chosenSpanDates.length > 0
      ? `${dateLabel(chosenSpanDates[0])}${
          chosenSpanDates[chosenSpanDates.length - 1] !== chosenSpanDates[0]
            ? `–${dateLabel(chosenSpanDates[chosenSpanDates.length - 1])}`
            : ''
        }`
      : '全部时间';

  const monthValue = monthsWithRecords.includes(month)
    ? month
    : monthsWithRecords[0] || defaultMonth;

  const pickStart =
    period === 'custom' ? rangeLo : period === 'all' ? '0000-01-01' : `${monthValue}-01`;
  const pickEnd =
    period === 'custom' ? rangeHi : period === 'all' ? '9999-12-31' : `${monthValue}-31`;
  const pickLabel =
    period === 'all'
      ? chosenSpan
      : period === 'custom'
        ? !rangeLo || !rangeHi
          ? '自定义时间'
          : rangeLo === rangeHi
            ? dateLabel(rangeLo)
            : `${dateLabel(rangeLo)}–${dateLabel(rangeHi)}`
        : monthLabel(monthValue);

  const start =
    who === 'current' ? `${defaultMonth}-01` : who === 'all' ? '0000-01-01' : pickStart;
  const end = who === 'current' ? `${defaultMonth}-31` : who === 'all' ? '9999-12-31' : pickEnd;
  const label =
    who === 'current' ? monthLabel(defaultMonth) : who === 'all' ? spanLabel : pickLabel;

  const chosenProjects = projects.filter((project) => chosenIds.includes(project.id));
  const counts = chosenProjects.map((project) => ({
    project,
    count: records.filter(
      (record) => record.projectId === project.id && inRange(record.date, start, end)
    ).length,
  }));
  const withData = counts.filter((item) => item.count > 0);
  const count = counts.reduce((sum, item) => sum + item.count, 0);

  // 自定义区间的小日历：只亮有记录的日子。
  const calAnchor = (activeEnd === 'from' ? fromValue : toValue).slice(0, 7);
  const calMonthValue = monthsWithRecords.includes(calMonth)
    ? calMonth
    : monthsWithRecords.includes(calAnchor)
      ? calAnchor
      : monthsWithRecords[0] || '';
  const calIndex = monthsWithRecords.indexOf(calMonthValue);

  const calCells = useMemo(() => {
    if (!calMonthValue) return [];
    const [year, monthNumber] = calMonthValue.split('-').map(Number);
    const total = new Date(year, monthNumber, 0).getDate();
    const lead = (new Date(year, monthNumber - 1, 1).getDay() + 6) % 7;
    const cells = [];
    for (let index = 0; index < lead; index += 1) cells.push(null);
    for (let day = 1; day <= total; day += 1) {
      cells.push(`${year}-${pad(monthNumber)}-${pad(day)}`);
    }
    return cells;
  }, [calMonthValue]);

  /// 有记录才可选；正在改开始，就不能晚于结束；正在改结束，就不能早于开始。
  const isSelectable = (day) => {
    if (!dateSet.has(day)) return false;
    if (activeEnd === 'from' && toValue && day > toValue) return false;
    if (activeEnd === 'to' && fromValue && day < fromValue) return false;
    return true;
  };

  const pickDay = (day) => {
    if (!isSelectable(day)) return;
    if (activeEnd === 'from') {
      setFrom(day);
      if (toValue && day > toValue) setTo(day);
      setActiveEnd('to');
    } else {
      setTo(day);
    }
  };

  const focusEnd = (which) => {
    setActiveEnd(which);
    const target = which === 'from' ? fromValue : toValue;
    if (target) setCalMonth(target.slice(0, 7));
  };

  const stepMonth = (delta) => {
    const next = monthsWithRecords[calIndex + delta];
    if (next) setCalMonth(next);
  };

  const toggle = (id) => {
    setPicked((list) => (list.includes(id) ? list.filter((item) => item !== id) : [...list, id]));
  };

  const toggleField = (key) => setFields((prev) => ({ ...prev, [key]: !prev[key] }));

  const anyField =
    fields.days || fields.overtime || fields.wage || fields.paid || fields.balance || fields.note;
  const imageOk = fields.days || fields.overtime || fields.wage || fields.paid || fields.balance;
  const canExport = count > 0 && anyField && (format !== 'image' || imageOk);

  const submit = () => {
    if (!canExport) return;
    const payload = { projectIds: chosenIds, start, end, label, fields, format };
    // 三种格式统一：成功就关面板，取消就留在这儿
    const run = format === 'image' ? onExportImage : onExport;
    Promise.resolve(run(payload))
      .then((ok) => {
        if (ok) onClose();
      })
      .catch(() => {});
  };

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('div', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "取消"

          })
          , _jsx('strong', { children: "导出工资单"

          })
          , _jsx('button', { type: "button", className: "link strong" , disabled: !canExport, onClick: submit, children: "导出"

          })
        ]})
        , _jsxs('div', { className: "group", children: [
          _jsxs('div', { className: "field choices-field" , children: [
            _jsx('span', { className: "field-label", children: "范围"

            })
            , _jsxs('span', { className: "choices", children: [
              _jsx('button', { type: "button", className: who === 'current' ? 'on' : '', 'aria-pressed': who === 'current', onClick: () => setWho('current'), children: "当前"

              })
              , _jsx('button', { type: "button", className: who === 'all' ? 'on' : '', 'aria-pressed': who === 'all', onClick: () => setWho('all'), children: "全部时间"

              })
              , _jsx('button', { type: "button", className: who === 'pick' ? 'on' : '', 'aria-pressed': who === 'pick', onClick: () => setWho('pick'), children: "自选"

              })
            ]})
          ]})
          , _jsxs('div', { className: "field choices-field" , children: [
            _jsx('span', { className: "field-label", children: "格式"

            })
            , _jsxs('span', { className: "choices", children: [
              _jsx('button', { type: "button", className: format === 'docx' ? 'on' : '', 'aria-pressed': format === 'docx', onClick: () => setFormat('docx'), children: "Word"

              })
              , _jsx('button', { type: "button", className: format === 'image' ? 'on' : '', 'aria-pressed': format === 'image', onClick: () => setFormat('image'), children: "图片"

              })
            ]})
          ]})
          , _jsxs('div', { className: "field choices-field" , children: [
            _jsx('span', { className: "field-label", children: "内容"

            })
            , _jsxs('span', { className: "choices compact" , children: [
              _jsx('button', { type: "button", className: fields.days ? 'on' : '', 'aria-pressed': fields.days, onClick: () => toggleField('days'), children: "工日"

              })
              , _jsx('button', { type: "button", className: fields.overtime ? 'on' : '', 'aria-pressed': fields.overtime, onClick: () => toggleField('overtime'), children: "加班"

              })
              , _jsx('button', { type: "button", className: fields.wage ? 'on' : '', 'aria-pressed': fields.wage, onClick: () => toggleField('wage'), children: "工资"

              })
              , _jsx('button', { type: "button", className: fields.paid ? 'on' : '', 'aria-pressed': fields.paid, onClick: () => toggleField('paid'), children: "支账"

              })
              , _jsx('button', { type: "button", className: fields.balance ? 'on' : '', 'aria-pressed': fields.balance, onClick: () => toggleField('balance'), children: "余额"

              })
              , _jsx('button', { type: "button", className: fields.note ? 'on' : '', 'aria-pressed': fields.note, onClick: () => toggleField('note'), children: "备注"

              })
            ]})
          ]})
          , who === 'pick' && (
            _jsx('div', { className: "checks", children: 
              projects.map((project) => (
                _jsxs('label', { className: "check-row", children: [
                  _jsx('input', { type: "checkbox", checked: picked.includes(project.id), onChange: () => toggle(project.id),} )
                  , _jsx('span', { className: "check-name", children: 
                    project.name || '未命名项目'
                  })
                  , _jsx('span', { className: "check-rate", children: 
                    project.daily > 0 ? `¥${amountFmt.format(project.daily)}/天` : '没设日薪'
                  })
                ]}, project.id)
              ))
            })
          )
        ]})
        , _jsx('p', { className: "caption", children: 
          format === 'image'
            ? '图片是汇总版，要看逐日明细请选 Word。'
            : 'Word 带逐日明细，按月分组，老板可以直接核对。'
        })
        , _jsx('div', { className: "group", children: 
          who === 'pick' ? (
            _jsxs(_Fragment, { children: [
              _jsxs('div', { className: "field choices-field" , children: [
                _jsx('span', { className: "field-label", children: "时间"

                })
                , _jsxs('span', { className: "choices", children: [
                  _jsx('button', { type: "button", className: period === 'pick' ? 'on' : '', 'aria-pressed': period === 'pick', onClick: () => setPeriod('pick'), children: "选月份"

                  })
                  , _jsx('button', { type: "button", className: period === 'custom' ? 'on' : '', 'aria-pressed': period === 'custom', onClick: () => setPeriod('custom'), children: "自定义"

                  })
                  , _jsx('button', { type: "button", className: period === 'all' ? 'on' : '', 'aria-pressed': period === 'all', onClick: () => setPeriod('all'), children: "全部时间"

                  })
                ]})
              ]})
              , period === 'pick' && (
                _jsxs('div', { className: "field", children: [
                  _jsx('span', { className: "field-label", children: "月份"

                  })
                  , _jsx('span', { className: "select-wrap note" , children: 
                    _jsx('select', { value: monthValue, onChange: (event) => setMonth(event.target.value), disabled: monthsWithRecords.length === 0, children: 
                      monthsWithRecords.map((key) => (
                        _jsx('option', { value: key, children: 
                          monthLabel(key)
                        }, key)
                      ))
                    })
                  })
                ]})
              )
              , period === 'custom' && (
                _jsxs(_Fragment, { children: [
                  _jsxs('div', { className: "field", children: [
                    _jsx('span', { className: "field-label", children: "开始"

                    })
                    , _jsx('button', { type: "button", className: `date-chip${activeEnd === 'from' ? ' on' : ''}`, onClick: () => focusEnd('from'), children: 
                      fromValue ? dateLabel(fromValue) : '没有可选日期'
                    })
                  ]})
                  , _jsxs('div', { className: "field", children: [
                    _jsx('span', { className: "field-label", children: "结束"

                    })
                    , _jsx('button', { type: "button", className: `date-chip${activeEnd === 'to' ? ' on' : ''}`, onClick: () => focusEnd('to'), children: 
                      toValue ? dateLabel(toValue) : '没有可选日期'
                    })
                  ]})
                  , calCells.length > 0 && (
                    _jsxs('div', { className: "calendar", children: [
                      _jsxs('div', { className: "cal-head", children: [
                        _jsx('button', { type: "button", className: "cal-nav", 'aria-label': "上个月", disabled: calIndex <= 0, onClick: () => stepMonth(-1), children: "‹"

                        })
                        , _jsx('strong', { children: 
                          monthLabel(calMonthValue)
                        })
                        , _jsx('button', { type: "button", className: "cal-nav", 'aria-label': "下个月", disabled: calIndex >= monthsWithRecords.length - 1, onClick: () => stepMonth(1), children: "›"

                        })
                      ]})
                      , _jsxs('div', { className: "cal-grid", children: [
                        ['一', '二', '三', '四', '五', '六', '日'].map((dow) => (
                          _jsx('span', { className: "cal-dow", children: 
                            dow
                          }, dow)
                        ))
                        , calCells.map((day, index) =>
                          day ? (
                            _jsx('button', { type: "button", className: `cal-day${
                                day === rangeLo || day === rangeHi ? ' on' : ''
                              }${day > rangeLo && day < rangeHi ? ' in' : ''}`, disabled: !isSelectable(day), onClick: () => pickDay(day), children: 
                              Number(day.slice(8))
                            }, day)
                          ) : (
                            _jsx('span', { className: "cal-pad",}, `pad-${index}` )
                          )
                        )
                      ]})
                    ]})
                  )
                ]})
              )
            ]})
          ) : (
            /* 当前 / 全部：时间由上面的选择决定，这里只显示、不能点。 */
            _jsxs('div', { className: "field off" , 'aria-disabled': "true", children: [
              _jsx('span', { className: "field-label", children: "时间"

              })
              , _jsx('span', { className: "field-value", children: 
                who === 'current' ? monthLabel(defaultMonth) : '全部时间'
              })
            ]})
          )
        })
        , _jsx('p', { className: "caption", children: 
          !anyField
            ? '先在「内容」里选一项要导出的数据。'
            : format === 'image' && !imageOk
              ? '图片至少要选工日、加班、工资、支账或余额里的其中一项。'
              : count === 0
            ? who === 'pick' && picked.length === 0
              ? '先勾选要导出的项目。'
              : dateKeys.length === 0
                ? who === 'pick'
                  ? '勾选的项目还没有记录，换一个项目。'
                  : '这个项目还没有记录。'
                : '这段时间没有记录，换个时间或项目。'
            : format === 'image'
              ? who === 'current'
                ? `将生成「${activeName}」${label} 的工资单图片（${count} 条记录）。`
                : who === 'all'
                  ? `将生成「${activeName}」全部时间的工资单图片（${count} 条记录）。`
                  : `将生成 ${withData.length} 个项目、${label} 的工资单图片（${count} 条记录）。`
              : who === 'current'
                ? `将导出「${activeName}」${label} 的 ${count} 条记录。`
                : who === 'all'
                  ? `将导出「${activeName}」的全部 ${count} 条记录（${spanLabel}）。`
                  : `将导出 ${withData.length} 个项目、${count} 条记录（${label}）。${
                      withData.length > 1 ? '每个项目一节，最后带合计。' : ''
                    }`
        })
        , _jsxs('div', { className: "datacard", children: [
          _jsxs('div', { className: "datacard-head", children: [
            _jsx('span', { className: "datacard-title", children: "可恢复的数据备份"

            })
            , _jsx('span', { className: "datacard-hint", children: "请存到云盘 / 另一台设备"

            })
          ]})
          , _jsxs('div', { className: "datacard-actions", children: [
            _jsx('button', { type: "button", onClick: onExportData, children: "导出数据（JSON）"

            })
            , _jsx('button', { type: "button", onClick: onImport, children: "导入数据"

            })
          ]})
          , _jsxs('p', { className: "datacard-foot", children: [
            `本机快照（最近一次修改前 · 重置后也会消失）：${
              autoBackupAt
                ? (() => {
                    const when = new Date(autoBackupAt);
                    return `${when.getMonth() + 1}月${when.getDate()}日 ${pad(when.getHours())}:${pad(
                      when.getMinutes()
                    )}`;
                  })()
                : '还没有'
            }`
            , _jsx('button', { type: "button", className: "datacard-restore", onClick: onRestoreAuto, children: "恢复"

            })
          ]})
        ]})
      ]})
    })
  );
}

/// 编辑 / 删除一笔支账。
function PaymentSheet({ payment, onSave, onDelete, onClose }) {
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);
  const [kind, setKind] = useState(payment.kind || 'living');
  const [date, setDate] = useState(payment.date || todayISO());
  const [amount, setAmount] = useState(
    Number(payment.amount) > 0 ? String(payment.amount) : ''
  );

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  const value = Math.max(0, Number(amount) || 0);
  const valid = Boolean(date) && Boolean(kind) && value > 0;

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('form', {
        className: "sheet",
        onClick: (event) => event.stopPropagation(),
        ...drag.handlers,
        style: drag.style,
        onSubmit: (event) => {
          event.preventDefault();
          if (!valid) return;
          onSave({ ...payment, kind, date, amount: round2(value) });
        },
 children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "取消"

          })
          , _jsx('strong', { children: "支账"

          })
          , _jsx('button', { type: "submit", className: "link strong" , disabled: !valid, children: "保存"

          })
        ]})
        , _jsxs('div', { className: "group", children: [
          _jsxs('div', { className: "field choices-field" , children: [
            _jsx('span', { className: "field-label", children: "类型"

            })
            , _jsx('span', { className: "choices", children: 
              Object.keys(KIND_LABELS).map((key) => (
                _jsx('button', {
                  type: "button",

                  className: kind === key ? 'on' : '',
                  'aria-pressed': kind === key,
                  onClick: () => setKind(key),
 children: 
                  KIND_LABELS[key]
                }, key)
              ))
            })
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "日期"

            })
            , _jsx('input', {
              type: "date",
              value: date,
              max: todayISO(),
              onChange: (event) => setDate(event.target.value),
              required: true,}
            )
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "金额"

            })
            , _jsx('input', {
              type: "number",
              inputMode: "decimal",
              min: "0",
              step: "0.01",
              value: amount,
              onChange: (event) => setAmount(event.target.value),
              placeholder: "0",}
            )
            , _jsx('span', { className: "unit", children: "元"

            })
          ]})
        ]})
        , _jsx('button', { type: "button", className: "remove", onClick: onDelete, children: "删除这笔"

        })
      ]})
    })
  );
}

/// 全部记录：出勤 + 支账合并成一条流水，带搜索。
function LedgerSheet({ projects, records, payments, onClose }) {
  const [shown, setShown] = useState(false);
  const [query, setQuery] = useState('');
  const [openKey, setOpenKey] = useState('');
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  const rows = useMemo(() => {
    const list = [];
    records.forEach((record) => {
      const project = projects.find((item) => item.id === record.projectId);
      const rates = projectRates(project);
      const hours = overtimeHours(record.overtime);
      const half = recordHalf(record);
      const dots = [record.status === 'work' ? 'work' : 'rest'];
      if (sumPayments(paymentsOnDate(payments, record.projectId, record.date)) > 0) dots.push('pay');
      list.push({
        key: `r-${record.id}`,
        dots,
        record,
        payList: paymentsOnDate(payments, record.projectId, record.date),
        date: record.date,
        project: (project && project.name) || '未命名项目',
        title:
          record.status === 'work'
            ? half === 'am'
              ? '上午半天'
              : half === 'pm'
                ? '下午半天'
                : '上班'
            : record.status === 'leave'
              ? '离场'
              : '休息',
        detail: hours > 0 ? `加班 ${trim(hours)} 小时` : '',
        wage: recordWage(record, rates.daily, rates.otHourly),
        pay: sumPayments(paymentsOnDate(payments, record.projectId, record.date)),
      });
    });
    (payments || []).forEach((item) => {
      const hasRecord = records.some(
        (record) => record.projectId === item.projectId && record.date === item.date
      );
      if (hasRecord) return;
      const project = projects.find((entry) => entry.id === item.projectId);
      list.push({
        key: `p-${item.id}`,
        dots: ['pay'],
        record: null,
        payList: [item],
        date: item.date,
        project: (project && project.name) || '未命名项目',
        title: kindLabel(item.kind) || '生活费',
        detail: '只有支账',
        wage: 0,
        pay: Number(item.amount) || 0,
      });
    });
    return list.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  }, [records, payments, projects]);

  const text = query.trim();
  const filtered = text
    ? rows.filter((row) => `${row.date} ${row.project} ${row.title} ${row.detail}`.includes(text))
    : rows;
  const shownRows = filtered;
  const totalWage = round2(filtered.reduce((sum, row) => sum + row.wage, 0));
  const totalPaid = round2(filtered.reduce((sum, row) => sum + row.pay, 0));

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('div', { className: "sheet tall" , onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "关闭"

          })
          , _jsx('strong', { children: "全部记录"

          })
          , _jsx('span', { className: "link ghost ledger-close-placeholder"  , 'aria-hidden': "true", children: "关闭"

          })
        ]})
        , _jsxs('label', { className: "ledger-search", children: [
          _jsx('svg', { viewBox: "0 0 24 24"   , 'aria-hidden': "true", children: 
            _jsx('path', { d: "M10.5 17.5a7 7 0 1 0 0-14 7 7 0 0 0 0 14Zm5 -2 5 5"                , fill: "none", stroke: "currentColor", strokeWidth: "2", strokeLinecap: "round",} )
          })
          , _jsx('input', {
            type: "search",
            value: query,
            onChange: (event) => setQuery(event.target.value),
            placeholder: "搜日期、项目、上班 / 加班 / 借支"    ,}
          )
        ]})
        , _jsx('div', { className: "ledger-sum", children: 
          `${filtered.length} 条 · 工资 ${yuan(totalWage)} · 支账 ${yuan(totalPaid)}`
        })
        , _jsxs('div', { className: "ledger-list", children: [
          shownRows.map((row) => (
            _jsxs('div', { className: `ledger-item${openKey === row.key ? ' open' : ''}`, children: [
              _jsxs('button', {
                type: "button",
                className: "ledger-row",
                onClick: () => setOpenKey(openKey === row.key ? '' : row.key),
                'aria-expanded': openKey === row.key,
 children: [
                _jsxs('span', { className: "ledger-date", children: [
                  _jsx('span', { className: "ledger-dots", 'aria-hidden': "true", children: 
                    row.dots.map((dot) => (
                      _jsx('i', { className: `ledger-dot ${dot}`,}, dot )
                    ))
                  })
                  , row.date
                ]})
                , _jsxs('span', { className: "ledger-main", children: [
                  _jsx('b', { children: 
                    row.project
                  })
                  , _jsx('em', { children: 
                    row.detail ? `${row.title} · ${row.detail}` : row.title
                  })
                ]})
                , _jsxs('span', { className: `ledger-money${row.pay > 0 ? ' has-pay' : ''}`, children: [
                  (row.record || row.wage > 0) && (
                    _jsx('b', { className: row.wage > 0 ? '' : 'zero', children: yuan(row.wage)})
                  )
                  , row.pay > 0 && _jsx('i', { children: `−${yuan(row.pay)}`})
                ]})
              ]})
              , openKey === row.key && (
                _jsxs('div', { className: "ledger-detail", children: [
                  row.record && (
                    _jsxs('div', {
                      className: `ledger-detail-row${row.record.status === 'work' ? '' : ' rest'}`,
 children: [
                      _jsx('span', { children: 
                        row.record.status === 'leave'
                          ? '离场'
                          : row.record.status === 'rest'
                            ? '休息'
                            : '上班'
                      })
                      , _jsx('b', { children: 
                        row.record.status === 'work'
                          ? `${trim(Number(row.record.days) || 0)} 个工日${
                              recordHalf(row.record) === 'am'
                                ? '（上午）'
                                : recordHalf(row.record) === 'pm'
                                  ? '（下午）'
                                  : ''
                            }`
                          : '—'
                      })
                    ]})
                  )
                  , row.record && overtimeHours(row.record.overtime) > 0 && (
                    _jsxs('div', { className: "ledger-detail-row", children: [
                      _jsx('span', { children: "加班"

                      })
                      , _jsx('b', { children: 
                        `${row.record.overtime.start}–${row.record.overtime.end} · ${trim(
                          overtimeHours(row.record.overtime)
                        )} 小时`
                      })
                    ]})
                  )
                  , row.wage > 0 && (
                    _jsxs('div', { className: "ledger-detail-row", children: [
                      _jsx('span', { children: "工资"

                      })
                      , _jsx('b', { children: 
                        yuan(row.wage)
                      })
                    ]})
                  )
                  , row.payList.map((item) => (
                    _jsxs('div', { className: "ledger-detail-row pay" , children: [
                      _jsx('span', { children: 
                        kindLabel(item.kind) || '生活费'
                      })
                      , _jsx('b', { children: 
                        `−${yuan(Number(item.amount) || 0)}`
                      })
                    ]}, item.id)
                  ))
                ]})
              )
            ]}, row.key)
          ))
          , filtered.length === 0 && (
            _jsx('p', { className: "ledger-empty", children: 
              text ? '没有匹配的记录' : '还没有记录'
            })
          )

        ]})
      ]})
    })
  );
}

function ProjectMenu({ project, canDelete, active, onSetActive, onSetLeft, onEdit, onDelete, onClose }) {
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('div', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsx('p', { className: "action-title", children: 
          project.name || '未命名项目'
        })
        , _jsxs('div', { className: "group", children: [
          !active && _jsx('button', { type: "button", className: "action-row", onClick: onSetActive, children: "设为在职"

          })
          , active && _jsx('button', { type: "button", className: "action-row", onClick: onSetLeft, children: "设为离职"

          })
          , _jsx('button', { type: "button", className: "action-row", onClick: onEdit, children: "编辑项目"

          })
          , _jsx('button', { type: "button", className: "action-row danger" , onClick: onDelete, disabled: !canDelete, children: "删除项目"

          })
        ]})
        , _jsx('div', { className: "group action-cancel" , children: 
          _jsx('button', { type: "button", className: "action-row", onClick: onClose, children: "取消"

          })
        })
        , !canDelete && _jsx('p', { className: "caption", children: "至少要留一个项目。"

        })
      ]})
    })
  );
}

/// 首页「今天」：一眼看到今天记没记，点一下就记。

/// 批量补记：选一段日期，一次填上上班或休息。
function BatchSheet({ projectId, projectName, defaultStart, defaultEnd, records, payments, onSave, onClose }) {
  const [from, setFrom] = useState(defaultStart);
  const [to, setTo] = useState(defaultEnd);
  const [fill, setFill] = useState('work');
  const [skip, setSkip] = useState(true);
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  const days = useMemo(() => {
    if (!from || !to || from > to) return [];
    const list = [];
    let cursor = from;
    for (let index = 0; index < 366 && cursor <= to; index += 1) {
      list.push(cursor);
      cursor = dayShift(cursor, 1);
    }
    return list;
  }, [from, to]);

  const existing = useMemo(
    () =>
      new Set(
        records.filter((record) => record.projectId === projectId).map((record) => record.date)
      ),
    [records, projectId]
  );

  // 任何带支账（生活费/借支/罚款/结清）的日期都不覆盖，免得不小心把金额抹掉。
  // 支账已拆到独立 payments；不能再查旧版的 record.paid（拆分后一直是 0）。
  const paymentDays = useMemo(
    () =>
      new Set(
        (payments || [])
          .filter((item) => item.projectId === projectId && Number(item.amount) > 0)
          .map((item) => item.date)
      ),
    [payments, projectId]
  );
  const writable = useMemo(
    () => days.filter((day) => !paymentDays.has(day) && (!skip || !existing.has(day))),
    [days, existing, skip, paymentDays]
  );
  const skippedCount = days.length - writable.length;
  const valid = writable.length > 0;

  const submit = (event) => {
    event.preventDefault();
    if (!valid) return;
    onSave(
      writable.map((day) => ({
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}-${day}`,
        projectId,
        date: day,
        status: fill === 'rest' ? 'rest' : 'work',
        days: fill === 'rest' ? 0 : 1,
        note: '',
        paid: 0,
        overtime: null,
      }))
    );
  };

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('form', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, onSubmit: submit, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('header', { className: "sheet-bar", children: [
          _jsx('button', { type: "button", className: "link", onClick: onClose, children: "取消"

          })
          , _jsx('strong', { children: "补记"

          })
          , _jsx('button', { type: "submit", className: "link strong" , disabled: !valid, children: "补记"

          })
        ]})
        , _jsxs('div', { className: "group", children: [
          _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "开始"

            })
            , _jsx('input', { type: "date", value: from, max: todayISO(), onChange: (event) => setFrom(event.target.value),} )
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "结束"

            })
            , _jsx('input', { type: "date", value: to, max: todayISO(), onChange: (event) => setTo(event.target.value),} )
          ]})
          , _jsxs('div', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "默认"

            })
            , _jsxs('span', { className: "choices", children: [
              _jsx('button', { type: "button", className: fill === 'work' ? 'on' : '', 'aria-pressed': fill === 'work', onClick: () => setFill('work'), children: "上班"

              })
              , _jsx('button', { type: "button", className: fill === 'rest' ? 'on' : '', 'aria-pressed': fill === 'rest', onClick: () => setFill('rest'), children: "休息"

              })
            ]})
          ]})
          , _jsxs('label', { className: "field", children: [
            _jsx('span', { className: "field-label", children: "跳过已有"

            })
            , _jsx('span', { className: "switch", children: 
              _jsx('input', { type: "checkbox", checked: skip, onChange: (event) => setSkip(event.target.checked),} )
            })
          ]})
        ]})
        , _jsx('p', { className: "caption", children: 
          from && to && from > to
            ? '结束日期不能早于开始日期。'
            : valid
              ? `将补记 ${writable.length} 天：${
                  from === to ? dayLabel(from) : `${dayLabel(from)}—${dayLabel(to)}`
                }。${
                  !skip && days.some((day) => existing.has(day))
                    ? '已有记录的那几天会被覆盖（加班、备注会清掉）。'
                    : skippedCount > 0
                      ? `其中 ${skippedCount} 天已有记录${
                          [...paymentDays].some((day) => day >= from && day <= to)
                          ? '或是有支账'
                            : ''
                        }，会跳过。`
                      : ''
                }`
              : '这段日期没有需要补记的日子。'
        })
      ]})
    })
  );
}


/// 首页「今天」的项目切换。

/// 关于：简单介绍这个工具。
function AboutSheet({ onClose }) {
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('div', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('div', { className: "about-head", children: [
          _jsx('span', { className: "about-mark", 'aria-hidden': "true", children: "记"

          })
          , _jsx('b', { className: "about-name", children: "记工"

          })
          , _jsx('span', { className: "about-version", children: 
            `版本 ${APP_VERSION}`
          })
        ]})
        , _jsx('p', { className: "about-intro", children: "给工地干活的人用的小工具：记每天上了几个工、加了多少班，自动算工资，月底能直接导出对账单。"

        })
        , _jsxs('ul', { className: "about-list", children: [
          _jsx('li', { children: "每个项目单独设日薪，时薪和加班时薪自动算"

          })
          , _jsx('li', { children: "记上班、半个工、休息，还能整段补记"

          })
          , _jsx('li', { children: "本月统计和项目余额，一眼看到还差多少钱"

          })
          , _jsx('li', { children: "可以导出 Word 或图片对账单，也能备份数据"

          })
        ]})
        , _jsx('p', { className: "about-note", children: "数据只存在这台手机的浏览器里，服务器没有副本；手机重置、清浏览器或换手机都会丢。请用「我的 → 备份数据（可恢复）」把 JSON 存到 iCloud 云盘、网盘或微信文件传输助手；新手机用「导入备份文件（JSON）」恢复。主屏幕图标与浏览器是分开的数据，换入口前先导出再导入。"

        })
        , _jsx('div', { className: "detail-actions", children: 
          _jsx('button', { type: "button", className: "detail-btn", onClick: onClose, children: "知道了"

          })
        })
      ]})
    })
  );
}

/// 项目总详情：从「我的」点项目卡进来。
function ProjectDetailSheet({
  project,
  records,
  payments,
  onPaymentsChange,
  active,
  onEdit,
  onOpenWork,
  onClose,
}) {
  const [shown, setShown] = useState(false);
  const drag = useSheetDrag(onClose);

  useEffect(() => {
    const frame = requestAnimationFrame(() => setShown(true));
    return () => cancelAnimationFrame(frame);
  }, []);

  const rates = projectRates(project);
  const own = records.filter((record) => record.projectId === project.id);
  const allWage = own.reduce((sum, record) => sum + recordWage(record, rates.daily, rates.otHourly), 0);
  const allPaid = sumPayments(pickPayments(payments, project.id));
  const allDays = own.reduce((sum, record) => sum + (Number(record.days) || 0), 0);
  const allHours = own.reduce((sum, record) => sum + overtimeHours(record.overtime), 0);
  const balance = round2(allWage - allPaid);
  const detailView = balanceView(allWage, allPaid, '应得工资余额');
  const { main, sub } = splitProjectName(project.name);

  // 支账明细：哪天、什么类型、多少钱，新的在上；点一行可以删
  const payList = (payments || [])
    .filter((item) => item.projectId === project.id && Number(item.amount) > 0)
    .sort((a, b) => (a.date < b.date ? 1 : -1));

  const [payEdit, setPayEdit] = useState(null);

  const savePayment = (next) => {
    if (!onPaymentsChange) return;
    onPaymentsChange((list) => [
      ...list.filter((entry) => entry.id !== next.id),
      { ...next, id: next.id || `pay-${Date.now().toString(36)}` },
    ]);
    setPayEdit(null);
  };

  const removePayment = (item) => {
    if (!onPaymentsChange) return;
    if (!confirm(`删除这笔 ${kindLabel(item.kind) || '支账'} ${yuan(Number(item.amount) || 0)}？`)) return;
    onPaymentsChange((list) => list.filter((entry) => entry.id !== item.id));
    setPayEdit(null);
  };

  const row = (label, value, sub) => (
    _jsxs('div', { className: "detail-row", children: [
      _jsxs('span', { className: "detail-row-label", children: [
        label
        , sub && (
          _jsx('em', { className: "detail-row-sub", children: 
            sub
          })
        )
      ]})
      , _jsx('b', { className: "detail-row-amount", children: 
        value
      })
    ]}, label)
  );

  return (
    _jsx('div', { className: `sheet-backdrop${shown ? ' shown' : ''}`, onClick: onClose, children: 
      _jsxs('div', { className: "sheet", onClick: (event) => event.stopPropagation(), ...drag.handlers, style: drag.style, children: [
        _jsx('div', { className: "sheet-grabber", 'aria-hidden': "true",} )
        , _jsxs('div', { className: "detail-head", children: [
          _jsxs('div', { className: "detail-name", children: [
            _jsx('b', { children: 
              main || '未命名项目'
            })
            , sub && _jsx('span', { children: 
              sub
            })
          ]})
          , _jsx('span', { className: `project-state${active ? ' on' : ''}`, children: 
            active ? '在职' : '离职'
          })
        ]})
        , _jsxs('div', { className: "detail-total", children: [
          _jsxs('div', { className: "detail-total-main", children: [
            _jsx('span', { children: 
              detailView.label
            })
            , _jsx('b', { children: 
              yuan(detailView.value)
            })
          ]})
          , _jsx('p', { className: "detail-total-sub", children: 
            `总工资 ${yuan(allWage)}　·　支账 ${yuan(allPaid)}`
          })
        ]})
        , _jsxs('section', { className: "detail-card", children: [
          _jsx('p', { className: "detail-section-title", children: "工时与单价"

          })
          , row(
            '工日',
            `${trim(allDays)} 个`,
            rates.daily > 0 ? `（日薪 ${yuan(rates.daily)}）` : '（未设日薪）'
          )
          , row(
            '加班',
            `${trim(allHours)} 小时`,
            rates.daily > 0 ? `（加班时薪 ${hourlyYuan(rates.otHourly)}）` : ''
          )
        ]})
        , payList.length > 0 && (
          _jsxs('section', { className: "detail-card", children: [
            _jsx('p', { className: "detail-section-title", children: 
              `支账明细 · 共 ${payList.length} 笔`
            })
            , payList.map((item) => (
              _jsxs('button', {
                type: "button",
                className: "detail-list-row",

                onClick: () => setPayEdit(item),
 children: [
                _jsx('span', { className: "detail-list-date", children: 
                  item.date
                })
                , _jsx('span', { className: "detail-list-kind", children: 
                  kindLabel(item.kind) || '生活费'
                })
                , _jsx('b', { children: 
                  yuan(Number(item.amount) || 0)
                })
              ]}, item.id)
            ))
          ]})
        )
        , payEdit && (
          _jsx(PaymentSheet, {
            payment: payEdit,
            onSave: savePayment,
            onDelete: () => removePayment(payEdit),
            onClose: () => setPayEdit(null),}
          )
        )
        , _jsxs('div', { className: "detail-actions", children: [
          _jsx('button', { type: "button", className: "detail-btn ghost" , onClick: onOpenWork, children: "在记工页查看"

          })
          , _jsx('button', { type: "button", className: "detail-btn", onClick: onEdit, children: "项目设置"

          })
        ]})
      ]})
    })
  );
}

/// 面板拖动：按住标题区上下拖，松手回弹（弹簧），往下拖够远就关掉。
function useSheetDrag(onClose) {
  const [phase, setPhase] = useState('idle');
  const [dy, setDy] = useState(0);
  const startY = useRef(0);

  const down = (event) => {
    if (phase !== 'idle') return;
    // 项目详情里还可能嵌着支账编辑面板；内层标题区只拖内层，别把外层一起拖动。
    if (event.currentTarget && event.target.closest('.sheet') !== event.currentTarget) return;
    if (!event.target.closest('.sheet-bar, .sheet-grabber, .detail-head, .about-head')) return;
    startY.current = event.clientY;
    setDy(0);
    setPhase('drag');
  };
  const move = (event) => {
    if (phase !== 'drag') return;
    const delta = event.clientY - startY.current;
    // 只允许往下拉：往上拉会把窗口底部抬起，露出底页
    setDy(delta > 0 ? Math.min(delta, 320) : 0);
  };
  const up = () => {
    if (phase !== 'drag') return;
    if (dy > 110) {
      setPhase('closing');
      setTimeout(() => onClose(), 240);
      return;
    }
    setPhase('settle');
    setDy(0);
    setTimeout(() => setPhase('idle'), 520);
  };

  const style =
    phase === 'drag'
      ? { transform: `translateY(${dy}px)`, transition: 'none' }
      : phase === 'settle'
        ? {
            transform: 'translateY(0px)',
            transition: 'transform 0.52s cubic-bezier(0.34, 1.6, 0.64, 1)',
          }
        : phase === 'closing'
          ? {
              transform: 'translateY(110%)',
              transition: 'transform 0.24s cubic-bezier(0.4, 0, 0.6, 1)',
            }
          : undefined;

  return {
    style,
    handlers: {
      onPointerDown: down,
      onPointerMove: move,
      onPointerUp: up,
      onPointerCancel: up,
      onPointerLeave: up,
    },
  };
}
