// LabelSync.gs: lets the labeling PC ask for a label refresh and download the finished lists.
// Add to doGet(e) in Code.gs, right after "try {":
//     if (action === 'labelRefresh' || action === 'labelFiles') return buildResponse(labelSync_(action, params), callback);
// Script property LABEL_KEY must match the key in "Refresh labels.ps1" on the labeling PC.
function labelSync_(action, params) {
  var key = PropertiesService.getScriptProperties().getProperty('LABEL_KEY');
  if (!key || params.key !== key) return { ok: false, error: 'not allowed' };
  var ss = SpreadsheetApp.openById('1Nrz05Rr8B1-5-2HXIXByy_pL6TH9U6wz-HUgu9LSkjw');
  if (action === 'labelRefresh') {
    var sh = ss.getSheetByName('Label Request') || ss.insertSheet('Label Request'), now = new Date().toISOString();
    sh.getRange(1, 1, 2, 1).setNumberFormat('@').setValues([['Asked'], [now]]);
    return { ok: true, asked: now };
  }
  var st = {}, s = ss.getSheetByName('Label Sync');
  if (s) s.getDataRange().getDisplayValues().slice(1).forEach(function (r) { st[r[0]] = r[1]; });
  var out = { ok: true, synced: st['Synced'] || '', lastTry: st['Last try'] || '', result: st['Result'] || '', loaded: st['Lots loaded'] || '0', held: st['Lots held back'] || '0', files: [] };
  if (params.data !== '1') return out;
  var f = ss.getSheetByName('Label Files');
  if (f) out.files = f.getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0]; }).map(function (r) { return { name: r[0], synced: r[1], lots: r[2], data: r[3] }; });
  return out;
}
