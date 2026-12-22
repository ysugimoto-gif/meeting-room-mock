function cancelByAdmin(reservationId, executorId, reason) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('reservations');
    const rows = sheet.getDataRange().getValues();
    const numericId = value => {
      if (typeof value !== 'number' &&
          (typeof value !== 'string' || !value.trim())) return NaN;
      const n = Number(value);
      return Number.isFinite(n) ? n : NaN;
    };
    const matches = (value, id) => numericId(value) === numericId(id);
    const index = rows.findIndex((row, i) => i > 0 && matches(row[0], reservationId));
    if (index < 0) {
      return { ok: false, message: '対象の予約が見つかりません。' };
    }

    const users = ss.getSheetByName('users').getDataRange().getValues();
    const user = users.find((row, i) => i > 0 && matches(row[0], executorId));
    if (!user || user[3] !== 'ADMIN') {
      return { ok: false, message: '代理キャンセルの権限がありません。' };
    }

    const text = reason == null ? '' : String(reason).trim();
    if (!text) {
      return { ok: false, message: '代理キャンセルの理由を入力してください。' };
    }
    if (Array.from(text).length > 200) {
      return { ok: false, message: '理由は200文字以内で入力してください。' };
    }
    if (rows[index][5] !== 'BOOKED') {
      return { ok: false, message: 'この予約はキャンセルできる状態ではありません。' };
    }

    const history = ss.getSheetByName('cancellations');
    const ids = history.getDataRange().getValues().slice(1);
    const nextId = ids.reduce((max, row) => Math.max(max, Number(row[0]) || 0), 0) + 1;
    sheet.getRange(index + 1, 6).setValue('CANCELED');
    history.appendRow([nextId, rows[index][0], user[0], new Date(), true,
      text.startsWith('=') ? "'" + text : text]);
    return { ok: true, message: 'キャンセルしました。' };
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}
