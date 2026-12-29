import {
  evaluateStaffArrivalStatus,
  evaluateStaffDepartureStatus,
  resolveStaffWorkSchedule,
  resolveEmployeeMealException,
  isReholzEmployeeRecord,
  isEmployeeExcludedFromAttendance,
  isEmployeeExcludedFromReport,
  normalizeStaffAttendanceCode,
  compactNik
} from '../attendance/attendance-logic.js?v=20261124-hrga-workspace-22';
import {
  buildContractWorkspaceQueue
} from '../contracts/contract-logic.js?v=20261124-hrga-workspace-22';
import {
  isEmployeeActive,
  getEmployeeEffectiveWindow,
  getLocalTodayIso,
  parseExternalDateToIso
} from '../../app/workspace-logic.js?v=20261124-hrga-workspace-22';

const REHOLZ_SOURCE_RE = /radin|reholz/i;
const IGNORED_RAW_SOURCE_RE = /radin|reholz|annual_leave|calendar|none/i;
const FAILED_BATCH_STATUS_RE = /fail|error|cancel/i;
const ABSENCE_CODES = new Set(['S', 'I', 'A', 'CT', 'CI', 'PC']);
const OFF_CODES = new Set(['OFF', 'L']);
const EMPTY_STATUS_CODES = new Set(['', '-', '—', 'PERLU_PEMERIKSAAN_HR']);
const PRESENT_CODES = new Set(['H', 'T', 'PA']);

function toIsoDateOnly(raw = '') {
  if (!raw) return '';
  const str = String(raw).trim();
  const direct = str.match(/^(\d{4}-\d{2}-\d{2})/);
  if (direct) return direct[1];
  return parseExternalDateToIso(str, { allowExcelSerial: false }) || '';
}

export function formatSlashDate(iso = '') {
  const clean = toIsoDateOnly(iso);
  if (!clean) return '-';
  const [y, m, d] = clean.split('-');
  return `${d}/${m}/${y}`;
}

function formatShortTime(timeStr = '') {
  const s = String(timeStr || '').trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return '';
  return `${String(m[1]).padStart(2, '0')}:${m[2]}`;
}

function timeToMinutes(timeStr = '') {
  const s = String(timeStr || '').trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return null;
  const hh = Number(m[1]);
  const mm = Number(m[2]);
  if (!Number.isFinite(hh) || !Number.isFinite(mm)) return null;
  return hh * 60 + mm;
}

function compareByNikThenName(a, b) {
  const nikA = String(a?.employeeNik || '').trim();
  const nikB = String(b?.employeeNik || '').trim();
  if (nikA && nikB && nikA !== nikB) {
    return nikA.localeCompare(nikB, 'en', { numeric: true });
  }
  if (nikA && !nikB) return -1;
  if (!nikA && nikB) return 1;
  return String(a?.fullName || '').localeCompare(String(b?.fullName || ''), 'id');
}

function sortUniqueDates(dates = []) {
  return [...new Set((dates || []).map(toIsoDateOnly).filter(Boolean))].sort();
}

export function resolveMitraLatestUploadCutoff(uploadBatches = [], rawEvents = [], todayIso = getLocalTodayIso()) {
  const capDate = toIsoDateOnly(todayIso) || getLocalTodayIso();
  let bestBatchDate = '';
  let bestBatch = null;

  for (const b of (Array.isArray(uploadBatches) ? uploadBatches : [])) {
    if (!b || typeof b !== 'object') continue;
    const src = String(b.source_type || '').trim();
    if (REHOLZ_SOURCE_RE.test(src)) continue;
    if (FAILED_BATCH_STATUS_RE.test(String(b.status || '').trim())) continue;
    const endIso = toIsoDateOnly(b.period_end || '');
    if (!endIso || endIso > capDate) continue;
    if (!bestBatchDate || endIso > bestBatchDate || (endIso === bestBatchDate && String(b.created_at || '') > String(bestBatch?.created_at || ''))) {
      bestBatchDate = endIso;
      bestBatch = b;
    }
  }

  if (bestBatchDate) {
    return {
      cutoffDate: bestBatchDate,
      cutoffSource: 'batch',
      batchFilename: String(bestBatch?.filename || '').trim(),
      batchSourceType: String(bestBatch?.source_type || '').trim()
    };
  }

  let bestRawDate = '';
  for (const ev of (Array.isArray(rawEvents) ? rawEvents : [])) {
    if (!ev || typeof ev !== 'object') continue;
    const src = String(ev.source_type || '').trim();
    if (IGNORED_RAW_SOURCE_RE.test(src)) continue;
    const workDate = toIsoDateOnly(ev.work_date || '');
    if (!workDate || workDate > capDate) continue;
    if (!bestRawDate || workDate > bestRawDate) {
      bestRawDate = workDate;
    }
  }

  if (bestRawDate) {
    return {
      cutoffDate: bestRawDate,
      cutoffSource: 'raw_events',
      batchFilename: '',
      batchSourceType: ''
    };
  }

  return {
    cutoffDate: capDate,
    cutoffSource: 'today',
    batchFilename: '',
    batchSourceType: ''
  };
}

function buildMealLookupMap(mealReport = null) {
  const map = new Map();
  if (!mealReport || typeof mealReport !== 'object') return map;
  const rows = Array.isArray(mealReport.rows)
    ? mealReport.rows
    : (Array.isArray(mealReport.summaries) ? mealReport.summaries : []);
  for (const row of rows) {
    if (!row || !Array.isArray(row.days)) continue;
    const nk = compactNik(row.employee_no || '');
    if (!nk) continue;
    for (const d of row.days) {
      if (!d?.work_date) continue;
      map.set(`${nk}|${toIsoDateOnly(d.work_date)}`, d);
    }
  }
  return map;
}

export function mergeMealIntoAttendanceSummaries(summaries = [], mealReport = null) {
  const mealMap = buildMealLookupMap(mealReport);
  if (!mealMap.size) return Array.isArray(summaries) ? summaries : [];
  return (Array.isArray(summaries) ? summaries : []).map(s => {
    if (!s || !Array.isArray(s.days)) return s;
    const nk = compactNik(s.employee_no || '');
    return {
      ...s,
      days: s.days.map(d => {
        if (!d?.work_date) return d;
        const m = mealMap.get(`${nk}|${toIsoDateOnly(d.work_date)}`);
        if (!m) return d;
        const mealAmt = Math.round(Number(m.mealAmount ?? m.amount ?? d.mealAmount ?? 0));
        return {
          ...d,
          mealAmount: mealAmt,
          getsMealAllowance: Boolean(m.eligible ?? m.getsMealAllowance ?? (mealAmt > 0)),
          mealOverridden: Boolean(m.overridden ?? m.manualOverride ?? m.mealOverridden ?? d.mealOverridden),
          mealReason: String(m.reason ?? m.mealReason ?? d.mealReason ?? '')
        };
      })
    };
  });
}

function groupEmployeeDateEntries(entries = []) {
  const grouped = new Map();
  for (const item of entries) {
    const key = `${compactNik(item.employeeNik)}|${String(item.fullName || '').trim().toUpperCase()}`;
    let bucket = grouped.get(key);
    if (!bucket) {
      bucket = {
        employeeNik: item.employeeNik || '',
        fullName: item.fullName || '-',
        companyEntity: item.companyEntity || 'MITRA',
        dates: [],
        notes: [],
        dateDetails: []
      };
      grouped.set(key, bucket);
    }
    if (item.workDate && !bucket.dates.includes(item.workDate)) {
      bucket.dates.push(item.workDate);
    }
    if (item.detail && !bucket.notes.includes(item.detail)) {
      bucket.notes.push(item.detail);
    }
    bucket.dateDetails.push({
      workDate: item.workDate || '',
      dateLabel: item.workDate ? formatSlashDate(item.workDate) : '',
      detail: item.detail || ''
    });
  }
  return [...grouped.values()]
    .map(b => {
      const sortedDates = sortUniqueDates(b.dates);
      const sortedDetails = [...b.dateDetails].sort((x, y) => String(x.workDate || '').localeCompare(String(y.workDate || '')));
      return {
        ...b,
        dates: sortedDates,
        dateLabels: sortedDates.map(formatSlashDate),
        dateDetails: sortedDetails,
        count: sortedDetails.length || sortedDates.length || 1
      };
    })
    .sort(compareByNikThenName);
}

export function buildAttendanceAuditFindings({
  summaries = [],
  rawEvents = [],
  employees = [],
  allEmployees = [],
  cutoffDate = '',
  periodStart = '',
  settings = null,
  mealReport = null,
  calendarDays = [],
  holidayDates = [],
  dayMeta = [],
  todayIso = ''
} = {}) {
  const effCutoff = toIsoDateOnly(cutoffDate) || getLocalTodayIso();
  const effStart = toIsoDateOnly(periodStart) || '';
  const effToday = toIsoDateOnly(todayIso) || getLocalTodayIso();
  const mergedSummaries = mergeMealIntoAttendanceSummaries(summaries, mealReport);
  const dirList = Array.isArray(allEmployees) && allEmployees.length ? allEmployees : (Array.isArray(employees) ? employees : []);
  const empByNik = new Map();
  const empWinByNik = new Map();
  for (const e of dirList) {
    const nk = compactNik(e?.employee_no || '');
    if (!nk) continue;
    if (!empByNik.has(nk)) empByNik.set(nk, e);
    if (!empWinByNik.has(nk)) empWinByNik.set(nk, getEmployeeEffectiveWindow(e));
  }
  const hasScopedEmployees = Array.isArray(employees) && employees.length > 0;
  const scopedNiks = hasScopedEmployees
    ? new Set(employees.map(e => compactNik(e?.employee_no || '')).filter(Boolean))
    : null;
  const attCfg = settings?.attendance || {};
  const mealEnabled = attCfg.mealAllowanceEnabled !== false;

  // Mirror ops-staff-views.js resolveAbsHolidayAndOffCols for exact holiday/off-day parity
  const holSet = new Set();
  for (const c of (Array.isArray(calendarDays) ? calendarDays : [])) {
    if (c?.cal_date && (c.day_type === 'HOLIDAY' || c.day_type === 'CUTI_BERSAMA')) {
      holSet.add(toIsoDateOnly(c.cal_date));
    }
  }
  for (const hd of (Array.isArray(holidayDates) ? holidayDates : [])) {
    const iso = toIsoDateOnly(hd);
    if (iso) holSet.add(iso);
  }
  const offColDates = new Set();
  const dayStats = new Map();
  for (const s of mergedSummaries) {
    if (!s || !Array.isArray(s.days)) continue;
    for (const d of s.days) {
      const wd = toIsoDateOnly(d?.work_date || '');
      if (!wd) continue;
      let st = dayStats.get(wd);
      if (!st) {
        st = { total: 0, off: 0 };
        dayStats.set(wd, st);
      }
      st.total++;
      const c = String(d.code || '').trim().toUpperCase();
      if (d.isHoliday || d.isSunday || d.isOffDay || c === 'OFF') {
        st.off++;
      }
    }
  }
  for (const m of (Array.isArray(dayMeta) ? dayMeta : [])) {
    const iso = toIsoDateOnly(m?.dateStr || '');
    if (!iso) continue;
    if (m.isHoliday) holSet.add(iso);
    if (m.isSunday || m.isOffDay || holSet.has(iso)) offColDates.add(iso);
  }
  for (const [wd, st] of dayStats.entries()) {
    if (holSet.has(wd)) {
      offColDates.add(wd);
      continue;
    }
    if (st.total > 0 && st.off >= Math.max(1, Math.ceil(st.total * 0.8))) {
      offColDates.add(wd);
    }
  }

  const emptyEntries = [];
  const anomalyEntries = [];
  const pendingApprovalEntries = [];
  const weirdTimeEntries = [];

  for (const s of mergedSummaries) {
    if (!s || !Array.isArray(s.days)) continue;
    const nk = compactNik(s.employee_no || '');
    const emp = empByNik.get(nk) || {
      employee_no: s.employee_no,
      full_name: s.employee_name,
      company_entity: s.company_entity,
      department: s.department,
      position: s.position,
      home_base: s.home_base
    };
    const isDriver = Boolean(s.is_driver) || /SOPIR|DRIVER/i.test(String(emp.position || s.position || '')) || /SOPIR|DRIVER/i.test(String(emp.department || s.department || ''));
    if (isDriver) continue;
    const empWin = empWinByNik.get(nk) || null;
    if (empWin) {
      if (empWin.startDate && empWin.startDate > effCutoff) continue;
      if (effStart && empWin.endDate && empWin.endDate < effStart) continue;
      if (empWin.manuallyInactivated && !empWin.endDate) continue;
    } else if (scopedNiks && !scopedNiks.has(nk)) {
      continue;
    }
    if (settings) {
      const exclTarget = {
        employee_no: emp.employee_no || s.employee_no,
        full_name: emp.full_name || s.employee_name
      };
      if (isEmployeeExcludedFromAttendance(exclTarget, settings)) continue;
      if (isEmployeeExcludedFromReport(exclTarget, settings, 'attendance')) continue;
    }
    const isReholzEmp = isReholzEmployeeRecord(emp);
    const mealEx = settings ? resolveEmployeeMealException(emp, attCfg) : null;
    const mealExcluded = mealEx?.mode === 'none';

    for (const d of s.days) {
      if (!d || typeof d !== 'object') continue;
      const workDate = toIsoDateOnly(d.work_date || '');
      if (!workDate || workDate > effCutoff) continue;
      if (effStart && workDate < effStart) continue;
      const isOutOfWindow = Boolean(
        d.isBlocked ||
        d.note === 'Belum bergabung' ||
        d.note === 'Belum aktif' ||
        d.note === 'Di luar masa kerja' ||
        d.source_type === 'pre_join' ||
        d.source_type === 'post_exit' ||
        (empWin?.startDate && workDate < empWin.startDate) ||
        (empWin?.endDate && workDate > empWin.endDate)
      );
      if (isOutOfWindow) continue;

      const rawCode = String(d.code || '').trim().toUpperCase();
      const isConfirmed = Boolean(d.is_confirmed);
      const isReholzRow = Boolean(d.source_type === 'radin_xlsx' || d.source_type === 'reholz_live' || isReholzEmp);
      const code = (rawCode && rawCode !== '-' && rawCode !== '—' && rawCode !== 'PERLU_PEMERIKSAAN_HR' && rawCode !== 'MENUNGGU_PERSETUJUAN')
        ? (normalizeStaffAttendanceCode(rawCode, { isReholz: isReholzRow && !isConfirmed, settings: settings || undefined }) || rawCode)
        : rawCode;
      const checkIn = formatShortTime(d.check_in || '');
      const checkOut = formatShortTime(d.check_out || '');
      const hasIn = Boolean(checkIn);
      const hasOut = Boolean(checkOut);
      const hasAnyPunch = hasIn || hasOut;
      const hasBothPunches = hasIn && hasOut;
      const mealAmt = Math.round(Number(d.mealAmount ?? 0));
      const getsMeal = Boolean(d.getsMealAllowance || mealAmt > 0);
      const isOffDay = Boolean(
        d.isSunday ||
        d.isHoliday ||
        d.isOffDay ||
        holSet.has(workDate) ||
        offColDates.has(workDate) ||
        OFF_CODES.has(code)
      );
      const isLewatHari = Boolean(d.isLewatHari || d.isOvernight);
      const reholzOntime = Boolean(d.reholzOntime || isReholzRow);
      const dow = new Date(`${workDate}T00:00:00Z`).getUTCDay();

      // 1. Menunggu Persetujuan (e.g. ReHolz pending HR approval)
      if (code === 'MENUNGGU_PERSETUJUAN') {
        pendingApprovalEntries.push({
          employeeNik: s.employee_no || '',
          fullName: s.employee_name || '-',
          companyEntity: s.company_entity || 'MITRA',
          workDate,
          detail: hasAnyPunch ? `Tap ${checkIn || '-'} / ${checkOut || '-'}` : 'Menunggu persetujuan'
        });
        continue;
      }

      // 2. Status Kosong / Perlu Pemeriksaan HR (matches Daily Attendance Conclusion missing marker)
      if (!isOffDay && EMPTY_STATUS_CODES.has(code) && workDate < effToday) {
        let reason = 'Status kosong';
        if (hasIn && !hasOut) reason = `Tanpa clock out (${checkIn})`;
        else if (!hasIn && hasOut) reason = `Tanpa clock in (${checkOut})`;
        else if (!hasAnyPunch) reason = 'Tanpa tap';
        emptyEntries.push({
          employeeNik: s.employee_no || '',
          fullName: s.employee_name || '-',
          companyEntity: s.company_entity || 'MITRA',
          workDate,
          detail: reason
        });
        continue;
      }

      // Schedule & arrival/departure evaluation for contradiction checks
      const sched = settings
        ? resolveStaffWorkSchedule(emp, workDate, settings)
        : { startTime: '07:30', endTime: dow === 6 ? '15:00' : '17:00', isSaturday: dow === 6 };
      const arrEval = hasIn && settings
        ? evaluateStaffArrivalStatus({ checkInTime: d.check_in, scheduleStart: sched.startTime, settings })
        : null;
      const depEval = hasOut && settings
        ? evaluateStaffDepartureStatus({ checkOutTime: d.check_out, scheduleEnd: sched.endTime, workDate, isOvernight: isLewatHari, settings })
        : null;

      // 3. Status Anomali (status vs jam absen / uang makan bentrok)
      if (code === 'PA') {
        const normalOut = depEval ? !depEval.isEarlyLeave : false;
        const reasons = [];
        if (normalOut) reasons.push(`pulang jam ${checkOut}`);
        if (getsMeal) reasons.push('dapat makan');
        if (reasons.length) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `PA tapi ${reasons.join(' & ')}`
          });
        }
      } else if (code === 'T') {
        if (arrEval && !arrEval.isLate && !isConfirmed) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `T tapi masuk jam ${checkIn}`
          });
        }
      } else if (code === 'H' && !isDriver && !reholzOntime && !isOffDay) {
        const lateConflict = arrEval?.isLate;
        const earlyConflict = depEval?.isEarlyLeave;
        if (lateConflict && earlyConflict) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `H tapi telat (${checkIn}) & pulang awal (${checkOut})`
          });
        } else if (lateConflict) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `H tapi telat (${checkIn})`
          });
        } else if (earlyConflict) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `H tapi pulang awal (${checkOut})`
          });
        } else if (!hasAnyPunch && !isConfirmed) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: 'H tanpa jam absen'
          });
        }
      } else if (ABSENCE_CODES.has(code)) {
        const conflicts = [];
        if (hasAnyPunch) conflicts.push(`ada tap (${checkIn || '-'}/${checkOut || '-'})`);
        if (getsMeal) conflicts.push('dapat makan');
        if (conflicts.length) {
          anomalyEntries.push({
            employeeNik: s.employee_no || '',
            fullName: s.employee_name || '-',
            companyEntity: s.company_entity || 'MITRA',
            workDate,
            detail: `${code} tapi ${conflicts.join(' & ')}`
          });
        }
      } else if (OFF_CODES.has(code) && getsMeal && !d.mealOverridden) {
        anomalyEntries.push({
          employeeNik: s.employee_no || '',
          fullName: s.employee_name || '-',
          companyEntity: s.company_entity || 'MITRA',
          workDate,
          detail: `${code} tapi dapat makan`
        });
      }

      // Missing meal allowance when punch pair looks completely eligible
      if (
        mealEnabled &&
        !mealExcluded &&
        !d.mealOverridden &&
        !isDriver &&
        !isOffDay &&
        !getsMeal &&
        mealAmt === 0 &&
        ['H', 'T'].includes(code) &&
        hasBothPunches &&
        !(dow === 6 && attCfg.saturdayMealEnabled === false) &&
        !(arrEval && !arrEval.getsMealAllowance) &&
        !(depEval && depEval.isEarlyMealForfeit) &&
        !(dow === 6 && attCfg.saturdayMealRequireCutoff !== false && depEval && !depEval.isSaturdayMealEligible)
      ) {
        anomalyEntries.push({
          employeeNik: s.employee_no || '',
          fullName: s.employee_name || '-',
          companyEntity: s.company_entity || 'MITRA',
          workDate,
          detail: `${code} (${checkIn}–${checkOut}) tanpa uang makan`
        });
      }

      // 4. Jam Absen Tidak Wajar
      if (hasBothPunches) {
        const inMin = timeToMinutes(checkIn);
        const outMin = timeToMinutes(checkOut);
        if (inMin !== null && outMin !== null) {
          const durationMin = isLewatHari && outMin < inMin ? (outMin + 1440 - inMin) : (outMin - inMin);
          if (durationMin <= 0) {
            weirdTimeEntries.push({
              employeeNik: s.employee_no || '',
              fullName: s.employee_name || '-',
              companyEntity: s.company_entity || 'MITRA',
              workDate,
              detail: `Jam pulang ≤ masuk (${checkIn}–${checkOut})`
            });
          } else if (durationMin < 120 && !isOffDay && !ABSENCE_CODES.has(code)) {
            weirdTimeEntries.push({
              employeeNik: s.employee_no || '',
              fullName: s.employee_name || '-',
              companyEntity: s.company_entity || 'MITRA',
              workDate,
              detail: `Durasi singkat (${checkIn}–${checkOut})`
            });
          } else if (durationMin > 16 * 60) {
            weirdTimeEntries.push({
              employeeNik: s.employee_no || '',
              fullName: s.employee_name || '-',
              companyEntity: s.company_entity || 'MITRA',
              workDate,
              detail: `Durasi > 16 jam (${checkIn}–${checkOut})`
            });
          }
        }
      }
      if (isOffDay && hasAnyPunch && code !== 'P' && !ABSENCE_CODES.has(code)) {
        weirdTimeEntries.push({
          employeeNik: s.employee_no || '',
          fullName: s.employee_name || '-',
          companyEntity: s.company_entity || 'MITRA',
          workDate,
          detail: `Tap di hari libur (${checkIn || '-'}/${checkOut || '-'}) · status ${code || '-'}`
        });
      }
    }
  }

  // 5. Raw Upload Exception Rows (up to cutoff)
  const rawExceptions = [];
  const seenEx = new Set();
  for (const ev of (Array.isArray(rawEvents) ? rawEvents : [])) {
    if (!ev?.is_exception) continue;
    const workDate = toIsoDateOnly(ev.work_date || '');
    if (!workDate || workDate > effCutoff) continue;
    if (effStart && workDate < effStart) continue;
    const nk = String(ev.employee_no || '').trim();
    const dedupeKey = `${compactNik(nk)}|${workDate}|${ev.exception_reason || ''}`;
    if (seenEx.has(dedupeKey)) continue;
    seenEx.add(dedupeKey);
    rawExceptions.push({
      employeeNik: nk,
      fullName: String(ev.employee_name || nk || '-').trim(),
      companyEntity: 'MITRA',
      workDate,
      detail: String(ev.exception_reason || 'Data upload exception').trim()
    });
  }

  return {
    emptyStatus: groupEmployeeDateEntries(emptyEntries),
    statusAnomalies: groupEmployeeDateEntries(anomalyEntries),
    pendingApproval: groupEmployeeDateEntries(pendingApprovalEntries),
    weirdTimes: groupEmployeeDateEntries(weirdTimeEntries),
    rawExceptions: groupEmployeeDateEntries(rawExceptions)
  };
}

export function buildContractAuditFindings({
  employees = [],
  interviews = [],
  applicants = [],
  workflowMap = new Map(),
  pkwtTypesMap = {},
  referenceDate = new Date()
} = {}) {
  const wfMap = workflowMap instanceof Map ? workflowMap : new Map();
  const queue = buildContractWorkspaceQueue({
    employees,
    interviews,
    applicants,
    pkwtTypesMap,
    referenceDate
  });
  const unposted = [];
  const seenKeys = new Set();

  for (const row of (queue.rows || [])) {
    const wf = wfMap.get(row.queueKey) || null;
    if (wf?.workflowStatus === 'posted') continue;
    seenKeys.add(row.queueKey);
    unposted.push({
      queueKey: row.queueKey,
      employeeNik: row.employeeNik || '',
      fullName: String(row.fullName || '-').trim().toUpperCase(),
      department: row.department || '',
      workflowStatus: wf?.workflowStatus === 'drafted' ? 'Draft' : 'Belum Draft',
      sourceLabel: row.sourceType === 'final_interview' ? 'Baru Masuk' : 'Perpanjangan',
      refDate: row.contractEndDate || row.workStartDate || '',
      dateLabel: row.contractEndDate ? formatSlashDate(row.contractEndDate) : (row.workStartDate ? formatSlashDate(row.workStartDate) : '-')
    });
  }

  for (const wf of wfMap.values()) {
    if (!wf || !wf.queueKey || seenKeys.has(wf.queueKey)) continue;
    if (wf.workflowStatus === 'posted') continue;
    unposted.push({
      queueKey: wf.queueKey,
      employeeNik: wf.employeeNik || '',
      fullName: String(wf.fullName || '-').trim().toUpperCase(),
      department: wf.department || '',
      workflowStatus: 'Draft',
      sourceLabel: wf.sourceType === 'final_interview' ? 'Baru Masuk' : 'Perpanjangan',
      refDate: wf.contractEndDate || wf.contractStartDate || '',
      dateLabel: wf.contractEndDate ? formatSlashDate(wf.contractEndDate) : (wf.contractStartDate ? formatSlashDate(wf.contractStartDate) : '-')
    });
  }

  unposted.sort((a, b) => {
    const draftBias = (a.workflowStatus === 'Draft' ? 0 : 1) - (b.workflowStatus === 'Draft' ? 0 : 1);
    if (draftBias !== 0) return draftBias;
    return String(a.fullName || '').localeCompare(String(b.fullName || ''), 'id');
  });

  return unposted;
}

export function buildEmployeeDataAuditFindings({
  employees = [],
  referenceDate = ''
} = {}) {
  const refIso = toIsoDateOnly(referenceDate) || getLocalTodayIso();
  const activeEmps = (Array.isArray(employees) ? employees : []).filter(e => isEmployeeActive(e));
  const nikCounts = new Map();
  for (const e of activeEmps) {
    const nk = compactNik(e?.employee_no || '');
    if (nk) nikCounts.set(nk, (nikCounts.get(nk) || 0) + 1);
  }

  const issues = [];
  for (const e of activeEmps) {
    const nk = String(e.employee_no || '').trim();
    const compact = compactNik(nk);
    const name = String(e.full_name || '-').trim().toUpperCase();
    const status = String(e.employment_status || '').trim().toUpperCase();
    const isPerm = ['TETAP', 'PERMANENT'].includes(status);
    const endDate = toIsoDateOnly(e.contract_end_date || '');
    const joinDate = toIsoDateOnly(e.join_date || '');
    const reasons = [];

    if (!compact) reasons.push('NIK kosong');
    else if ((nikCounts.get(compact) || 0) > 1) reasons.push('NIK duplikat');

    if (!joinDate) reasons.push('Tgl masuk kosong');

    if (!isPerm) {
      if (!endDate) {
        reasons.push('Akhir kontrak kosong');
      } else if (endDate < refIso) {
        reasons.push(`Kontrak lewat (${formatSlashDate(endDate)})`);
      }
    }

    if (reasons.length) {
      issues.push({
        employeeNik: nk,
        fullName: name,
        companyEntity: e.company_entity || 'MITRA',
        detail: reasons.join(' · ')
      });
    }
  }

  return issues.sort(compareByNikThenName);
}

export function formatWorkspaceAuditCopyText(report = {}) {
  const lines = [];
  const cutoffLabel = report?.cutoff?.cutoffDate ? formatSlashDate(report.cutoff.cutoffDate) : '-';
  lines.push(`Audit Operasional (Cutoff Mitra: ${cutoffLabel})`);
  lines.push('');

  let hasAny = false;
  for (const cat of (report.categories || [])) {
    if (!cat.items?.length) continue;
    hasAny = true;
    lines.push(`${cat.label} (${cat.items.length}):`);
    for (const item of cat.items) {
      if (cat.key === 'status_kosong') {
        const nik = item.employeeNik ? `${item.employeeNik}\t` : '';
        const dates = (item.dateLabels || []).join(', ');
        lines.push(`${nik}${item.fullName}\t${dates}`);
      } else if (cat.key === 'kontrak_belum_post') {
        lines.push(`${item.fullName}${item.workflowStatus ? ` (${item.workflowStatus})` : ''}`);
      } else if (item.dateDetails?.length) {
        const nik = item.employeeNik ? `${item.employeeNik} ` : '';
        for (const d of item.dateDetails) {
          lines.push(`${nik}${item.fullName} ${d.dateLabel}${d.detail ? ` (${d.detail})` : ''}`);
        }
      } else {
        const nik = item.employeeNik ? `${item.employeeNik} ` : '';
        lines.push(`${nik}${item.fullName}${item.detail ? ` (${item.detail})` : ''}`);
      }
    }
    lines.push('');
  }

  if (!hasAny) {
    lines.push('Tidak ada temuan audit.');
  }
  return lines.join('\n').trim();
}

export function buildWorkspaceAuditReport({
  cutoff = null,
  periodKey = '',
  periodStart = '',
  periodEnd = '',
  summaries = [],
  rawEvents = [],
  employees = [],
  allEmployees = [],
  interviews = [],
  applicants = [],
  workflowMap = new Map(),
  pkwtTypesMap = {},
  settings = null,
  mealReport = null,
  calendarDays = [],
  holidayDates = [],
  dayMeta = [],
  todayIso = '',
  referenceDate = ''
} = {}) {
  const effCutoff = cutoff?.cutoffDate || toIsoDateOnly(referenceDate) || getLocalTodayIso();
  const dirEmployees = (Array.isArray(allEmployees) && allEmployees.length ? allEmployees : employees) || [];

  const att = buildAttendanceAuditFindings({
    summaries,
    rawEvents,
    employees,
    allEmployees: dirEmployees,
    cutoffDate: effCutoff,
    periodStart,
    settings,
    mealReport,
    calendarDays,
    holidayDates,
    dayMeta,
    todayIso
  });

  const unpostedContracts = buildContractAuditFindings({
    employees: dirEmployees,
    interviews,
    applicants,
    workflowMap,
    pkwtTypesMap,
    referenceDate: effCutoff
  });

  const employeeIssues = buildEmployeeDataAuditFindings({
    employees: dirEmployees,
    referenceDate: effCutoff
  });

  const categories = [
    {
      key: 'status_kosong',
      label: 'Status Kosong',
      tone: 'rose',
      targetView: 'attendanceReport',
      items: att.emptyStatus,
      count: att.emptyStatus.length
    },
    {
      key: 'status_anomali',
      label: 'Status Anomali',
      tone: 'amber',
      targetView: 'attendanceReport',
      items: att.statusAnomalies,
      count: att.statusAnomalies.length
    },
    {
      key: 'kontrak_belum_post',
      label: 'Kontrak Belum di Post',
      tone: 'gold',
      targetView: 'contracts',
      items: unpostedContracts,
      count: unpostedContracts.length
    },
    {
      key: 'pending_approval',
      label: 'Menunggu Approval',
      tone: 'blue',
      targetView: 'attendanceReport',
      items: att.pendingApproval,
      count: att.pendingApproval.length
    },
    {
      key: 'jam_tidak_wajar',
      label: 'Jam Tidak Wajar',
      tone: 'amber',
      targetView: 'attendanceReport',
      items: att.weirdTimes,
      count: att.weirdTimes.length
    },
    {
      key: 'data_karyawan',
      label: 'Data Karyawan',
      tone: 'slate',
      targetView: 'employees',
      items: employeeIssues,
      count: employeeIssues.length
    },
    {
      key: 'raw_exception',
      label: 'Upload Exception',
      tone: 'rose',
      targetView: 'attendanceUpload',
      items: att.rawExceptions,
      count: att.rawExceptions.length
    }
  ];

  const totalIssues = categories.reduce((sum, c) => sum + c.count, 0);
  const criticalCount = categories
    .filter(c => c.tone === 'rose' || c.key === 'status_anomali')
    .reduce((sum, c) => sum + c.count, 0);

  const report = {
    cutoff: cutoff || { cutoffDate: effCutoff, cutoffSource: 'today', batchFilename: '', batchSourceType: '' },
    periodKey,
    periodStart,
    periodEnd,
    totalIssues,
    criticalCount,
    categories,
    generatedAt: new Date().toISOString()
  };
  report.copyText = formatWorkspaceAuditCopyText(report);
  return report;
}
