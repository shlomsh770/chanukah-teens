// Add to the Apps Script project. At the very start of doPost add:
//   const d0 = JSON.parse(e.postData.contents);
//   if (d0.kind === 'survey' || d0.kind === 'survey_parents') return survey_(d0);

const SURVEYS = {
  survey: {
    sheet: 'סקר',
    head: ['תאריך', 'חלת שניצל', 'וופל בלגי', 'גלידה', 'משחק', 'הרצאה', 'שכונה', 'מה לשפר', 'שם'],
    rate: ['food1', 'food2', 'food3', 'game', 'lecture'],
    text: [['hood', 60], ['comment', 500], ['name', 60]]
  },
  survey_parents: {
    sheet: 'סקר הורים',
    head: ['תאריך', 'התרשמות', 'איך שמע', 'אירוע רצוי', 'מתי', 'תשלום', 'מה חשוב', 'לקחת חלק', 'לעדכן', 'מה לשפר', 'שם'],
    rate: ['rate'],
    text: [['heard', 60], ['events', 60], ['when', 60], ['pay', 60], ['imp', 60], ['join', 60], ['upd', 60], ['comment', 500], ['name', 60]]
  }
};

function survey_(d) {
  const cfg = SURVEYS[d.kind];
  if (!cfg) return out_({ ok: false, err: 'kind' });
  if (d.website) return out_({ ok: true });                  // honeypot
  if (over_(d.kind, 120, 60)) return out_({ ok: false, err: 'busy' });
  const rate = k => { const n = Number(d[k]); return n >= 1 && n <= 5 ? n : ''; };
  const txt = (v, n) => safe(String(v == null ? '' : v).replace(/[<>]/g, '').trim().slice(0, n));
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sh = ss.getSheetByName(cfg.sheet);
    if (!sh) {
      sh = ss.insertSheet(cfg.sheet);
      sh.appendRow(cfg.head);
      sh.setRightToLeft(true);
      sh.setFrozenRows(1);
    }
    const row = [Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm')]
      .concat(cfg.rate.map(rate))
      .concat(cfg.text.map(t => txt(d[t[0]], t[1])));
    sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return out_({ ok: true });
}
