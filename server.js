// server.js — with delete-row and close-excel features
const express = require('express');
const path = require('path');
const bodyParser = require('body-parser');
const ExcelJS = require('exceljs');
const fs = require('fs');
const cors = require('cors');
const glob = require('glob');
const { exec } = require('child_process');

const PORT = 3000;
const EXCEL_FILE = path.join(__dirname, 'judging.xlsx');
const BACKUP_GLOB = path.join(__dirname, 'judging_backup_*.xlsx');
const DIVISIONS = ['technical', 'editorial', 'design', 'promotional'];

// Criteria array items: [name, maxPoints]
const CRITERIA = {
  technical: [
    ['Problem Solving & Logic', 15],
    ['Algorithmic Thinking', 10],
    ['Code Efficiency & Optimization', 10],
    ['System Design & Architecture', 10],
    ['Knowledge of Tools/Frameworks', 10],
    ['Debugging & Error Handling', 10],
    ['Version Control & Team Collaboration', 5],
    ['Innovation / Creativity in Solution', 10],
    ['Technical Communication / Clarity', 10],
    ['Overall Potential & Passion', 10]
  ],
  editorial: [
    ['Grammar & Language Proficiency', 15],
    ['Clarity of Expression', 10],
    ['Creativity in Writing', 10],
    ['Content Structure & Flow', 10],
    ['Research Depth / Accuracy', 10],
    ['Tone Consistency (Formal/Informal)', 5],
    ['Originality & Fresh Perspective', 10],
    ['Engagement & Readability', 10],
    ['Relevance to Topic / Theme', 10],
    ['Critical Thinking / Insight', 10]
  ],
  design: [
    ['Creativity & Concept', 15],
    ['Visual Composition / Layout', 10],
    ['Typography & Font Selection', 10],
    ['Color Harmony & Contrast', 10],
    ['UI/UX Principles', 10],
    ['Attention to Detail', 10],
    ['Software Proficiency (Figma, PS, AI, etc.)', 10],
    ['Consistency & Branding Sense', 10],
    ['Originality of Idea', 10],
    ['Presentation Quality & Explanation', 5]
  ],
  promotional: [
    ['Communication Skills & Confidence', 15],
    ['Marketing Strategy / Planning', 10],
    ['Creativity in Campaign Ideas', 10],
    ['Understanding of Audience Targeting', 10],
    ['Social Media Awareness / Trends', 10],
    ['Collaboration & Team Spirit', 10],
    ['Data-Driven Thinking / Analytics', 10],
    ['Presentation & Persuasion', 10],
    ['Problem Solving / Adaptability', 10],
    ['Leadership Potential', 5]
  ]
};

// --- helper functions (ensure workbook, append row, merge backups, etc.) ---
// (same logic as before to ensure sheets, append with backup fallback, merging backups on startup)

async function ensureExcel() {
  const workbook = new ExcelJS.Workbook();
  if (fs.existsSync(EXCEL_FILE)) {
    try { await workbook.xlsx.readFile(EXCEL_FILE); }
    catch (err) { console.warn('Could not read existing judging.xlsx (locked?)'); }
  }
  DIVISIONS.forEach(div => {
    const headers = CRITERIA[div].map(c => c[0]);
    let sheet = workbook.getWorksheet(div);
    if (!sheet) {
      sheet = workbook.addWorksheet(div);
      sheet.addRow(['id','name','timestamp','notes','total', ...headers]);
    } else {
      const first = sheet.getRow(1);
      if (!first || first.cellCount < 5) {
        try { sheet.spliceRows(1,1); } catch(e) {}
        sheet.insertRow(1, ['id','name','timestamp','notes','total', ...headers]);
      }
    }
  });
  try { await workbook.xlsx.writeFile(EXCEL_FILE); }
  catch (err) { console.warn('Could not write headers to primary (locked?)'); }
}

async function appendRowToPrimaryOrBackup(div, rowObj) {
  const workbook = new ExcelJS.Workbook();
  if (fs.existsSync(EXCEL_FILE)) {
    try { await workbook.xlsx.readFile(EXCEL_FILE); }
    catch (err) { /* continue with empty workbook */ }
  }
  let sheet = workbook.getWorksheet(div);
  if (!sheet) {
    sheet = workbook.addWorksheet(div);
    sheet.addRow(['id','name','timestamp','notes','total', ...CRITERIA[div].map(c => c[0])]);
  }
  const criterionValues = CRITERIA[div].map(c => rowObj.scores && Object.prototype.hasOwnProperty.call(rowObj.scores, c[0]) ? rowObj.scores[c[0]] : '');
  const row = [rowObj.id, rowObj.name, rowObj.timestamp, rowObj.notes, rowObj.total, ...criterionValues];
  sheet.addRow(row);

  try {
    await workbook.xlsx.writeFile(EXCEL_FILE);
    return { primary: true, path: EXCEL_FILE };
  } catch (err) {
    const backupPath = EXCEL_FILE.replace('.xlsx', `_backup_${Date.now()}.xlsx`);
    await workbook.xlsx.writeFile(backupPath);
    return { primary: false, path: backupPath };
  }
}

async function mergeBackupsIfAny() {
  const backupFiles = glob.sync(BACKUP_GLOB);
  if (!backupFiles.length) return;
  const primaryWorkbook = new ExcelJS.Workbook();
  try {
    if (fs.existsSync(EXCEL_FILE)) await primaryWorkbook.xlsx.readFile(EXCEL_FILE);
  } catch (err) {
    console.warn('Primary locked - cannot merge backups now.');
    return;
  }
  for (const b of backupFiles) {
    const wb = new ExcelJS.Workbook();
    try {
      await wb.xlsx.readFile(b);
    } catch (e) { console.warn('Skipping unreadable backup', b); continue; }
    DIVISIONS.forEach(div => {
      const backupSheet = wb.getWorksheet(div);
      if (!backupSheet) return;
      let targetSheet = primaryWorkbook.getWorksheet(div);
      if (!targetSheet) {
        targetSheet = primaryWorkbook.addWorksheet(div);
        targetSheet.addRow(['id','name','timestamp','notes','total', ...CRITERIA[div].map(c => c[0])]);
      }
      backupSheet.eachRow((r, rowNumber) => {
        if (rowNumber === 1) return;
        const vals = r.values;
        const rowVals = [];
        for (let i = 1; i < vals.length; i++) rowVals.push(vals[i] === undefined ? '' : vals[i]);
        targetSheet.addRow(rowVals);
      });
    });
    try { fs.unlinkSync(b); console.info('Merged & removed backup', b); } catch(e){ console.warn('Could not remove backup', b); }
  }
  try { await primaryWorkbook.xlsx.writeFile(EXCEL_FILE); console.info('Backups merged to primary.'); }
  catch (err) { console.warn('Could not write merged primary (locked).'); }
}

async function getLeaderboard() {
  const workbook = new ExcelJS.Workbook();
  const leader = {};
  DIVISIONS.forEach(d => (leader[d] = []));
  if (!fs.existsSync(EXCEL_FILE)) return leader;
  try { await workbook.xlsx.readFile(EXCEL_FILE); }
  catch (err) { console.warn('Primary locked — returning empty leaderboard'); return leader; }
  DIVISIONS.forEach(div => {
    const sheet = workbook.getWorksheet(div);
    if (!sheet) return;
    sheet.eachRow((r, rowNumber) => {
      if (rowNumber === 1) return;
      const v = r.values;
      const id = v[1] || '';
      const name = v[2] || '';
      const timestamp = v[3] || '';
      const notes = v[4] || '';
      const total = Number(v[5]) || 0;
      leader[div].push({ id, name, timestamp, notes, total });
    });
    leader[div].sort((a,b) => b.total - a.total);
  });
  return leader;
}

// Delete a row by id from a specific division sheet. Returns {deleted: true/false, whereWritten: path}
async function deleteRowById(division, id) {
  if (!DIVISIONS.includes(division)) throw new Error('Invalid division');
  // Try primary first
  if (!fs.existsSync(EXCEL_FILE)) return { deleted: false, reason: 'Primary missing' };
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.readFile(EXCEL_FILE);
  } catch (err) {
    // Primary locked: we cannot delete from it. Try to create a backup merge path by reading backups and deleting from them.
    return { deleted: false, reason: 'Primary locked: cannot modify' };
  }
  const sheet = workbook.getWorksheet(division);
  if (!sheet) return { deleted: false, reason: 'Sheet not found' };
  let found = false;
  let foundRowNumber = null;
  sheet.eachRow((r, rowNumber) => {
    if (rowNumber === 1) return;
    const vals = r.values;
    if ((vals[1] || '') === id) {
      found = true;
      foundRowNumber = rowNumber;
    }
  });
  if (!found) return { deleted: false, reason: 'Row ID not found in primary' };
  sheet.spliceRows(foundRowNumber, 1);
  try {
    await workbook.xlsx.writeFile(EXCEL_FILE);
    return { deleted: true, where: EXCEL_FILE };
  } catch (err) {
    // If write failed (locked between read/write), we couldn't delete — inform caller.
    return { deleted: false, reason: 'Write failed when deleting (file locked?)' };
  }
}

// Attempt to force-close Excel application (Windows only). This will kill excel.exe process forcibly.
function closeExcelProcesses() {
  return new Promise((resolve, reject) => {
    const platform = process.platform;
    if (platform === 'win32') {
      exec('taskkill /IM excel.exe /F', (err, stdout, stderr) => {
        if (err) {
          return reject({ ok: false, error: err.message, stdout, stderr });
        }
        return resolve({ ok: true, stdout, stderr });
      });
    } else if (platform === 'darwin') {
      // macOS: try pkill -f Microsoft\ Excel
      exec(`osascript -e 'tell application "Microsoft Excel" to quit'`, (err, stdout, stderr) => {
        if (err) return reject({ ok: false, error: err.message, stdout, stderr });
        return resolve({ ok: true, stdout, stderr });
      });
    } else {
      // Linux or others
      exec('pkill -f excel || true', (err, stdout, stderr) => {
        if (err) return reject({ ok: false, error: err.message, stdout, stderr });
        return resolve({ ok: true, stdout, stderr });
      });
    }
  });
}

// Export (same as earlier)
async function exportToExcel(res) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'DSC Judging System';
  workbook.created = new Date();
  const leaderboard = await getLeaderboard();
  const summary = workbook.addWorksheet('Summary');
  summary.addRow(['Division','Total Candidates','Average Score','Highest Score','Lowest Score']);
  DIVISIONS.forEach(div => {
    const rows = leaderboard[div] || [];
    const totalCnt = rows.length;
    const avg = totalCnt ? (rows.reduce((s,r) => s + r.total, 0) / totalCnt).toFixed(2) : '0.00';
    const hi = totalCnt ? Math.max(...rows.map(r => r.total)) : 0;
    const lo = totalCnt ? Math.min(...rows.map(r => r.total)) : 0;
    summary.addRow([div.charAt(0).toUpperCase()+div.slice(1), totalCnt, avg, hi, lo]);
  });
  DIVISIONS.forEach(div => {
    const sh = workbook.addWorksheet(div.charAt(0).toUpperCase() + div.slice(1));
    const headers = CRITERIA[div].map(c => c[0]);
    sh.addRow(['Rank','Name','Total Score','Notes','Date', ...headers]);
    (leaderboard[div] || []).forEach((r, i) => {
      sh.addRow([i+1, r.name, r.total, r.notes || '', new Date(r.timestamp).toLocaleString(), ...headers.map(()=> '')]);
    });
  });
  res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename=dsc-judging-export-${Date.now()}.xlsx`);
  await workbook.xlsx.write(res);
  res.end();
}

// --- Start server and routes ---
(async () => {
  await ensureExcel();
  await mergeBackupsIfAny();
  // after await mergeBackupsIfAny();
setInterval(() => {
  mergeBackupsIfAny().catch(err => console.warn('Periodic merge failed:', err));
}, 2 * 60 * 1000); // every 2 minutes


  const app = express();
  app.use(cors());
  app.use(bodyParser.json());
  app.use(express.static(path.join(__dirname, 'public')));

  app.get('/api/criteria', (req, res) => res.json({ criteria: CRITERIA }));

  app.get('/api/leaderboard', async (req, res) => {
    try {
      const lb = await getLeaderboard();
      res.json({ leaderboard: lb });
    } catch (err) {
      console.error('Leaderboard error', err);
      res.status(500).json({ error: 'Server error' });
    }
  });

  app.post('/api/submit', async (req, res) => {
    try {
      const { name, division, scores, notes } = req.body;
      if (!DIVISIONS.includes(division)) return res.status(400).json({ error: 'Invalid division' });

      const total = Object.values(scores || {}).reduce((s,v) => s + Number(v || 0), 0);
      const rowObj = {
        id: `${division}-${Date.now()}`,
        name: name || 'Unknown',
        division,
        scores,
        notes: notes || '',
        total,
        timestamp: new Date().toISOString()
      };

      const result = await appendRowToPrimaryOrBackup(division, rowObj);
      const lb = await getLeaderboard();
      res.json({ ok: true, row: rowObj, writeTo: result.path, primary: result.primary, leaderboard: lb });
    } catch (err) {
      console.error('Submit error', err);
      res.status(500).json({ error: 'Failed to save — server error' });
    }
  });

  // DELETE route to delete a row by id from a division sheet
  app.delete('/api/delete/:division/:id', async (req, res) => {
    try {
      const { division, id } = req.params;
      const result = await deleteRowById(division, id);
      if (result.deleted) {
        const leaderboard = await getLeaderboard();
        return res.json({ ok: true, where: result.where, leaderboard });
      } else {
        return res.status(400).json({ ok: false, reason: result.reason || 'Not deleted' });
      }
    } catch (err) {
      console.error('Delete error', err);
      res.status(500).json({ ok: false, error: 'Server error while deleting' });
    }
  });

  // POST to close excel processes on server machine
  app.post('/api/close-excel', async (req, res) => {
    try {
      const confirm = req.body && req.body.confirm; // require confirm=true to run
      if (!confirm) return res.status(400).json({ ok: false, error: 'Confirmation required (send {confirm:true})' });
      const out = await closeExcelProcesses();
      // After killing excel, try merging backups now
      setTimeout(() => { mergeBackupsIfAny().catch(e => console.warn('merge after close failed:', e)); }, 1500);
      res.json({ ok: true, result: out });
    } catch (err) {
      console.error('Close excel error', err);
      res.status(500).json({ ok: false, error: err });
    }
  });

  app.get('/api/export', async (req, res) => {
    try { await exportToExcel(res); } catch (err) { console.error('Export failed:', err); res.status(500).json({ error: 'Export failed' }); }
  });

  app.listen(PORT, () => console.log(`✅ Server running at http://localhost:${PORT}`));
})();
