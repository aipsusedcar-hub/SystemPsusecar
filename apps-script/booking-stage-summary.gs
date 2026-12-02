// ใช้แทนฟังก์ชัน getBookingDeliveryMasterSummary_ เดิมใน config.gs ของโปรเจกต์ Apps Script
function getBookingDeliveryMasterSummary_(payload) {
  requireValidBdToken_(payload.token);

  const bookingMode = bdText_(payload.bookingMode) === 'range' ? 'range' : 'month';
  const bookingMonth = bdNormalizeMonthKey_(payload.bookingMonth);
  const bookingStartDate = bdNormalizeDateISO_(payload.bookingStartDate);
  const bookingEndDate = bdNormalizeDateISO_(payload.bookingEndDate);
  const commissionMonth = bdNormalizeMonthKey_(payload.commissionMonth);

  if (bookingMode === 'range') {
    if (!bookingStartDate || !bookingEndDate) throw new Error('ช่วงวันที่จองไม่ครบ');
    if (bookingStartDate > bookingEndDate) throw new Error('ช่วงวันที่จองไม่ถูกต้อง');
  } else if (!bookingMonth) {
    throw new Error('ไม่พบเดือนยอดจอง');
  }
  if (!commissionMonth) throw new Error('ไม่พบเดือนคอมยอดปล่อย หรือรูปแบบเดือนไม่ถูกต้อง');

  const ss = SpreadsheetApp.openById(BD_MASTER_SPREADSHEET_ID);
  ensureMasterV3Sheets_(ss);
  const master = readMasterRecords_(ss);
  const importLog = ss.getSheetByName(BD_IMPORT_LOG_SHEET);
  const lastImportRow = importLog.getLastRow();
  const latestSourceFile = lastImportRow > 1
    ? importLog.getRange(lastImportRow, 2).getDisplayValue().trim()
    : '';
  const teamMap = new Map();
  let deliveryTotal = 0;

  function ensureTeam_(business) {
    const raw = bdText_(business['ทีมสาขา']);
    const key = bdNormalizeTeamBranchKey_(raw);
    if (!teamMap.has(key)) {
      teamMap.set(key, { key: key, name: raw || 'ไม่ระบุทีมสาขา', booking: 0, signed: 0, approved: 0, delivery: 0 });
    }
    return teamMap.get(key);
  }

  const stages = [
    { field: 'วันเวลาจอง', key: 'booking', seen: new Set() },
    { field: 'วันที่เซ็นต์', key: 'signed', seen: new Set() },
    { field: 'อนุมัติ', key: 'approved', seen: new Set() }
  ];
  const stageTotals = { booking: 0, signed: 0, approved: 0 };

  master.forEach(function(rec) {
    const b = rec.business || {};
    if (!bdIsCompanyPage_(b['ทราบข่าว'])) return;
    const team = ensureTeam_(b);

    if (bdNormalizeMonthKey_(b['เดือนคอม']) === commissionMonth && bdText_(b['ปล่อยรถ'])) {
      deliveryTotal++;
      team.delivery++;
    }

    // ไฟล์รายวันบางชุดอัปเดตเฉพาะรายการที่มีในไฟล์ ทำให้รายการเก่ายังมีสถานะพบ
    if (!latestSourceFile || bdText_(rec.lastSource).trim() !== latestSourceFile ||
        bdText_(rec.presentLatest).trim() !== 'พบ') return;

    const vehicle = bdNormalizeVehicle_(b['ลำดับรถ']);
    stages.forEach(function(stage) {
      const date = b[stage.field];
      if (!bdBookingDateMatches_(date, bookingMode, bookingMonth, bookingStartDate, bookingEndDate)) return;
      const key = vehicle + '||' + bdNormalizeDateKey_(date);
      if (stage.seen.has(key)) return;
      stage.seen.add(key);
      stageTotals[stage.key]++;
      team[stage.key]++;
    });
  });

  const teams = Array.from(teamMap.values()).sort((a, b) => String(a.name).localeCompare(String(b.name), 'th'));
  return {
    success: true,
    summary: {
      booking: stageTotals.booking,
      signed: stageTotals.signed,
      approved: stageTotals.approved,
      delivery: deliveryTotal,
      total: stageTotals.booking + deliveryTotal,
      teams: teams,
      masterCount: master.length,
      bookingMode: bookingMode,
      bookingMonth: bookingMonth,
      bookingStartDate: bookingStartDate,
      bookingEndDate: bookingEndDate,
      commissionMonth: commissionMonth,
      rules: {
        sourceFilter: 'ทราบข่าว = เพจบริษัท',
        bookingFilter: bookingMode === 'range' ? 'วันเวลาจองตามช่วงวันที่' : 'วันเวลาจองตามเดือน',
        bookingDedupe: 'ลำดับรถและวันเวลาจอง',
        bookingLatestSnapshotFilter: 'ไฟล์ต้นทางล่าสุดตรงกับไฟล์รายวันล่าสุดที่นำเข้า Master และสถานะพบ',
        signedFilter: 'ไฟล์รายวันล่าสุด + วันที่เซ็นต์ในช่วงที่เลือก + ตัดซ้ำลำดับรถ/วันที่เซ็นต์',
        approvedFilter: 'ไฟล์รายวันล่าสุด + วันที่อนุมัติในช่วงที่เลือก + ตัดซ้ำลำดับรถ/วันที่อนุมัติ',
        deliveryFilter: 'เดือนคอมที่เลือกและมีวันที่ปล่อย',
        deliveryDateRequired: true
      }
    }
  };
}
