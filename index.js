const express = require('express');
const cors = require('cors');
const { google } = require('googleapis');
const path = require('path');
const fs = require('fs');
const zlib = require('zlib');

const app = express();
const port = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ limit: '50mb', extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

// ==========================================
// 🛡️ ระบบเข้าคิวป้องกันข้อมูลชนกัน (Mutex Lock)
// ==========================================
class AsyncLock {
  constructor() {
    this.queue = [];
    this.isLocked = false;
  }
  async acquire() {
    if (this.isLocked) {
      await new Promise(resolve => this.queue.push(resolve));
    }
    this.isLocked = true;
  }
  release() {
    if (this.queue.length > 0) {
      const resolve = this.queue.shift();
      resolve();
    } else {
      this.isLocked = false;
    }
  }
}
const sheetLock = new AsyncLock();

// 🩹 FIX: กันเซิร์ฟเวอร์ล่มเงียบ ๆ จาก Promise ที่ไม่มีใคร catch
process.on('unhandledRejection', (err) => {
  console.error('❌ Unhandled rejection:', err && err.message ? err.message : err);
});

// 🩹 FIX: สร้าง index Wave -> แถว ครั้งเดียว แทนการวนทุกแถวซ้ำต่อทุกรายการ (O(n×m) กิน CPU/RAM มาก)
function buildRowIndexByWave(rows, waveColIdx = 0) {
  const map = new Map();
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row || !row[waveColIdx]) continue;
    const wId = standardizeWaveId(row[waveColIdx]);
    let list = map.get(wId);
    if (!list) { list = []; map.set(wId, list); }
    list.push(i);
  }
  return map;
}

// ==========================================
// ⚙️ การตั้งค่า Google Sheets
// ==========================================
const DB_SPREADSHEET_ID = '1TL-tj-BrvYM7i_wNHlA0x641_VOqfT9SLpmm2NZATOo';
const keyFilePath = path.join(__dirname, 'key.json');
let sheets = null;
let drive = null;
let isSheetsDbConfigured = false;

if (fs.existsSync(keyFilePath)) {
  const sheetsAuth = new google.auth.GoogleAuth({
    keyFile: keyFilePath,
    scopes: [
      'https://www.googleapis.com/auth/spreadsheets',
      'https://www.googleapis.com/auth/drive'
    ],
  });
  sheets = google.sheets({ version: 'v4', auth: sheetsAuth });
  drive = google.drive({ version: 'v3', auth: sheetsAuth });
  isSheetsDbConfigured = true;
  console.log('✅ โหลดการตั้งค่า Google Sheets สำเร็จ');
  initSheetsHeaders(); 
} else {
  console.warn('⚠️ ไม่พบไฟล์ key.json ระบบอาจทำงานไม่สมบูรณ์');
}

// ==========================================
// 🛠️ ฟังก์ชันตั้งค่าตาราง & สร้างชีตอัตโนมัติ
// ==========================================
const SUMMARY_HEADERS = [
  'Wave_Number', 'Planned_Load_Date', 'Planned_Load_Time', 'Transporter', 'Vehicle_Type', 'Owner_Code', 'Total_Qty',
  'Allocate_Status', 'Allocate_OnTime',
  'Print_Status', 'Print_OnTime',
  'Pick_Status', 'Pick_OnTime',
  'QC_Status', 'QC_OnTime',
  'Truck_Status', 'Truck_OnTime',
  'Load_Status', 'Load_OnTime'
];

const HOURLY_ALLOC_HEADERS = [
  'Date', 'Hour', 'DM02_Qty', 'DP02_Qty', 'Other_Qty', 'Total_Qty'
];

async function initSheetsHeaders() {
  if (!isSheetsDbConfigured) return;
  try {
    const waveHeaders = [
      'Wave_Number', 'Planned_Pick_Date', 'Planned_Pick_Time', 'Planned_Load_Date', 'Planned_Load_Time',
      'Trip_No', 'Transporter', 'Vehicle_Type', 'Vehicle_Booking_No', 'Branch_Name', 'Branch_Code',
      'Order_Number', 'Owner_Code', 'Order_Type', 'Is_HUB', 'Time_Change_Count', 'Total_Qty',
      'Status_Allocate', 'User_Allocate', 'Time_Allocate',
      'Status_Print', 'User_Print', 'Time_Print',
      'Status_Pick', 'User_Pick', 'Picked_Complete_Timestamp',
      'Status_Check', 'User_Check', 'QC_Complete_Timestamp',
      'Status_Truck', 'User_Truck', 'Hist_Truck_Time',
      'Status_Load', 'User_Load', 'Hist_Load_Time', 'Time_Load_Start', 'Dock_Door', 'License_Plate',
      'Created_At', 'Imported_At', 'Is_Urgent',      // <-- เก็บบรรทัดนี้ไว้
      'WMS_204_Status', 'WMS_204_Allocated_Qty', 'WMS_204_Total_Qty', 'WMS_204_Display_Qty'
    ];
    const logHeaders = ['timestamp', 'user', 'waveId', 'action'];
    const settingsHeaders = ['Setting_Key', 'Setting_Value'];

    const checkAndCreateSheet = async (sheetName, headers) => {
      try {
        await sheets.spreadsheets.values.get({ spreadsheetId: DB_SPREADSHEET_ID, range: `${sheetName}!A1` });
      } catch (error) {
        try {
          await sheets.spreadsheets.batchUpdate({
            spreadsheetId: DB_SPREADSHEET_ID,
            requestBody: { requests: [{ addSheet: { properties: { title: sheetName } } }] }
          });
          console.log(`✅ สร้างแผ่นงาน "${sheetName}" อัตโนมัติ`);
        } catch (e) {} 
      }
      
      try {
        const res = await sheets.spreadsheets.values.get({ spreadsheetId: DB_SPREADSHEET_ID, range: `${sheetName}!A1:ZZ1` });
        if (!res.data.values || res.data.values.length === 0) {
          await sheets.spreadsheets.values.update({
            spreadsheetId: DB_SPREADSHEET_ID,
            range: `${sheetName}!A1`,
            valueInputOption: 'USER_ENTERED',
            requestBody: { values: [headers] },
          });
        }
      } catch (e) {}
    };

    await checkAndCreateSheet('Wave_Monitoring', waveHeaders);
    await checkAndCreateSheet('System_Logs', logHeaders);
    await checkAndCreateSheet('Dashboard_Summary', SUMMARY_HEADERS);
    await checkAndCreateSheet('Hourly_Allocation', HOURLY_ALLOC_HEADERS); 
    await checkAndCreateSheet('Settings', settingsHeaders);

    await loadSettingsFromSheet();

  } catch (error) {
    console.error('❌ ตรวจสอบหัวตาราง Google Sheets ไม่สำเร็จ:', error.message);
  }
}

// ==========================================
// ⚙️ การตั้งค่าระบบ (Settings) ใน Memory
// ==========================================
const CURRENT_SHIFT_SETTINGS = { morningStart: '07:00', morningEnd: '16:00', nightStart: '19:00', nightEnd: '04:00' };
let defaultSettings = { 
  slas: { '4W': 30, '6W': 45, '10W': 60, TRACTOR: 90 }, 
  penaltyRate: 100, 
  shifts: { ...CURRENT_SHIFT_SETTINGS }, 
  maxLimits: { DM02: 35000, DP02: 25000, Other: 100000 },
  beans: { 0: 'TNC/เคทู', 1: 'กรีนโนเวท', 2: 'กรีนโนเวท', 3: 'TNC/เคทู', 4: 'TNC/เคทู', 5: 'TNC/เคทู', 6: 'กรีนโนเวท' },
  last204Time: 'ยังไม่ได้อัปเดต'
};

async function loadSettingsFromSheet() {
  if (!isSheetsDbConfigured) return;
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: DB_SPREADSHEET_ID, range: 'Settings!A2:B' });
    const rows = res.data.values;
    if (rows && rows.length > 0) {
      rows.forEach(row => {
        const key = row[0];
        const val = row[1];
        if (!key || val === undefined) return;
        try {
          if (['slas', 'shifts', 'maxLimits', 'beans'].includes(key)) {
            defaultSettings[key] = JSON.parse(val);
          } else if (key === 'penaltyRate') {
            defaultSettings[key] = Number(val);
          } else {
            defaultSettings[key] = val; 
          }
        } catch(e) {}
      });
      console.log('✅ โหลดการตั้งค่า (Settings) จาก Google Sheets ล่าสุดสำเร็จ');
    }
  } catch (error) {
    console.warn('⚠️ ยังไม่มีข้อมูล Settings ใน Sheets');
  }
}

async function saveSettingsToSheet() {
  if (!isSheetsDbConfigured) return;
  try {
    const values = [
      ['Setting_Key', 'Setting_Value'],
      ['slas', JSON.stringify(defaultSettings.slas || {})],
      ['penaltyRate', String(defaultSettings.penaltyRate || 100)],
      ['shifts', JSON.stringify(defaultSettings.shifts || {})],
      ['maxLimits', JSON.stringify(defaultSettings.maxLimits || {})],
      ['beans', JSON.stringify(defaultSettings.beans || {})],
      ['last204Time', String(defaultSettings.last204Time || 'ยังไม่ได้อัปเดต')]
    ];
    await sheets.spreadsheets.values.clear({ spreadsheetId: DB_SPREADSHEET_ID, range: 'Settings!A1:Z' });
    await sheets.spreadsheets.values.update({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Settings!A1',
      valueInputOption: 'USER_ENTERED',
      requestBody: { values },
    });
  } catch (error) {
    console.error('❌ บันทึก Settings ลง Sheets ไม่สำเร็จ:', error.message);
  }
}

// 🟢 โชว์เฉพาะตัวเลข 10 หลัก
function standardizeWaveId(id) {
  if (!id) return '';
  const num = String(id).replace(/[^0-9]/g, '').replace(/^0+/, '');
  return (num === '' ? '0' : num).padStart(10, '0');
}

// ==========================================
// 📊 Dashboard Summary On-Time Logic
// ==========================================
async function updateDashboardSummary(dbWaves) {
  if (!isSheetsDbConfigured) return;
  try {
    const summaryData = dbWaves.map(w => {
      let targetMs = null;
      if (w.Planned_Load_Date) {
        const timeStr = (w.Planned_Load_Time || '00:00').trim();
        const formattedTime = timeStr.length === 5 ? timeStr + ':00' : timeStr;
        const d = new Date(`${w.Planned_Load_Date}T${formattedTime}+07:00`);
        if (!isNaN(d.getTime())) targetMs = d.getTime();
      }

      const checkSLA = (actualTimeStr, minusMins) => {
        if (!actualTimeStr || actualTimeStr === '-' || actualTimeStr === '') return 'Pending';
        let cleanTimeStr = actualTimeStr.trim().replace(' ', 'T');
        if (cleanTimeStr.length === 19) cleanTimeStr += '+07:00'; 

        const actualDate = new Date(cleanTimeStr);
        if (isNaN(actualDate.getTime())) return 'Pending';
        if (!targetMs) return 'No_Plan'; 
        
        const slaLimitTime = targetMs - (minusMins * 60000); 
        return actualDate.getTime() <= slaLimitTime ? 'On-Time' : 'Late';
      };

      return [
        w.Wave_Number || '', w.Planned_Load_Date || '', w.Planned_Load_Time || '', 
        w.Transporter || '', w.Vehicle_Type || '', w.Owner_Code || '', w.Total_Qty || 0,
        w.Status_Allocate || '', checkSLA(w.Time_Allocate, 180), 
        w.Status_Print || '', checkSLA(w.Time_Print, 120),       
        w.Status_Pick || '', checkSLA(w.Picked_Complete_Timestamp, 90), 
        w.Status_Check || '', checkSLA(w.QC_Complete_Timestamp, 30),    
        w.Status_Truck || '', checkSLA(w.Hist_Truck_Time, 15),          
        w.Status_Load || '', checkSLA(w.Hist_Load_Time, 0)              
      ];
    });

    const values = [SUMMARY_HEADERS, ...summaryData];

    await sheets.spreadsheets.values.clear({ spreadsheetId: DB_SPREADSHEET_ID, range: `Dashboard_Summary!A1:ZZ` });
    await sheets.spreadsheets.values.update({
      spreadsheetId: DB_SPREADSHEET_ID, range: `Dashboard_Summary!A1`,
      valueInputOption: 'USER_ENTERED', requestBody: { values },
    });
  } catch (err) {
    console.error('❌ อัปเดต Dashboard_Summary ขัดข้อง:', err.message);
  }
}

// ==========================================
// 📈 Hourly Allocation Logic
// ==========================================
async function updateHourlyAllocation(dbWaves) {
  if (!isSheetsDbConfigured) return;
  try {
    const agg = {};
    const processedWaves = new Set(); // 🟢 ป้องกัน 1 Wave บวกหลายออเดอร์

    dbWaves.forEach(w => {
      if (w.Status_Allocate === 'done' && w.Time_Allocate && w.Time_Allocate !== '-') {
        
        const waveId = standardizeWaveId(w.Wave_Number);
        if (processedWaves.has(waveId)) return;
        processedWaves.add(waveId);

        let tStr = String(w.Time_Allocate).trim().replace(' ', 'T');
        if (tStr.length === 19) tStr += '+07:00'; 
        
        const d = new Date(tStr);
        if (isNaN(d.getTime())) return;

        const dateStr = d.toLocaleDateString('en-CA', { timeZone: 'Asia/Bangkok' });
        const hourStr = d.toLocaleTimeString('en-GB', { hour: '2-digit', timeZone: 'Asia/Bangkok' }).slice(0, 2);

        const key = `${dateStr}_${hourStr}`;
        if (!agg[key]) {
          agg[key] = { Date: dateStr, Hour: `${hourStr}:00`, DM02_Qty: 0, DP02_Qty: 0, Other_Qty: 0, Total_Qty: 0 };
        }

        // 🟢 ดึงยอด Allocated Qty มาคำนวณก่อน ถ้าไม่มีค่อยดึงยอด Total
        let qty = Number(w.WMS_204_Allocated_Qty) || Number(w.WMS_Allocated_Qty) || Number(w.Allocated_Qty) || Number(w.WMS_204_Total_Qty) || Number(w.Total_Qty) || 0;
        let owner = String(w.Owner_Code || '').toUpperCase();

        if (owner.includes('DM02')) agg[key].DM02_Qty += qty;
        else if (owner.includes('DP02')) agg[key].DP02_Qty += qty;
        else agg[key].Other_Qty += qty;

        agg[key].Total_Qty += qty;
      }
    });

    const sortedKeys = Object.keys(agg).sort((a, b) => a.localeCompare(b));
    const sheetData = sortedKeys.map(k => [
      agg[k].Date, agg[k].Hour, agg[k].DM02_Qty, agg[k].DP02_Qty, agg[k].Other_Qty, agg[k].Total_Qty
    ]);

    const values = [HOURLY_ALLOC_HEADERS, ...sheetData];

    await sheets.spreadsheets.values.clear({ spreadsheetId: DB_SPREADSHEET_ID, range: `Hourly_Allocation!A1:ZZ` });
    await sheets.spreadsheets.values.update({
      spreadsheetId: DB_SPREADSHEET_ID, range: `Hourly_Allocation!A1`,
      valueInputOption: 'USER_ENTERED', requestBody: { values },
    });
    console.log('✅ อัปเดต Hourly_Allocation สำเร็จ');
  } catch (err) {
    console.error('❌ อัปเดต Hourly_Allocation ขัดข้อง:', err.message);
  }
}

// ==========================================
// 🚀 API Endpoints หลัก
// ==========================================

app.get('/api/logs', async (req, res) => {
  try {
    if (!isSheetsDbConfigured) return res.json([]);
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'System_Logs!A:D',
    });
    const rows = response.data.values;
    if (!rows || rows.length <= 1) return res.json([]);

    let logs = rows.slice(1).map(row => ({
      ts: row[0] || '',
      user: row[1] || '',
      waveId: standardizeWaveId(row[2] || ''), // 🟢 โชว์แค่ตัวเลข 10 หลักใน Logs
      action: row[3] || ''
    }));
    logs = logs.reverse().slice(0, 300); 
    res.json(logs);
  } catch (err) {
    res.json([]);
  }
});

app.post('/api/logs/save', async (req, res) => {
  await sheetLock.acquire();
  try {
    if (!isSheetsDbConfigured) return res.json({ success: true });
    const rowData = [
      new Date(req.body.ts).toISOString(),
      req.body.user || '',
      req.body.waveId || '',
      req.body.action || ''
    ];
    await sheets.spreadsheets.values.append({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'System_Logs!A:D',
      valueInputOption: 'USER_ENTERED',
      insertDataOption: 'INSERT_ROWS',
      requestBody: { values: [rowData] },
    });
    res.json({ success: true });
  } catch (e) {
    res.status(500).json({ success: false });
  } finally {
    sheetLock.release();
  }
});

function parseNumericQty(value) {
  if (value === null || value === undefined) return 0;
  const cleaned = String(value).trim().replace(/,/g, '').replace(/\s/g, '');
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.round(parsed) : 0;
}

async function fetchWaveDataFromSheets() {
  if (!isSheetsDbConfigured) return [];
  try {
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    const rows = response.data.values;
    if (!rows || rows.length === 0) return [];
    
    const headers = rows[0];
    const data = rows.slice(1).map((row, index) => {
      let obj = { _rowIndex: index + 2 };
      headers.forEach((header, i) => {
        obj[header] = (row[i] !== undefined && row[i] !== '') ? row[i] : null; 
      });
      return obj;
    });
    return data;
  } catch (err) {
    return [];
  }
}

// Cache ลดคอขวด 
let waveDataCache = null;      // เก็บเป็น JSON string สำเร็จรูป ไม่ต้อง stringify ใหม่ทุก request
let waveDataGzip = null;       // 🟢 ฉบับบีบอัด gzip (ลดปริมาณข้อมูลออก ~80-90% ให้อยู่ในโควต้า bandwidth ฟรี)
let waveDataLastFetch = 0;
const CACHE_TTL = 10000;
// 🩹 FIX: ทุกครั้งที่มีการเขียนข้อมูล version จะเพิ่มขึ้น -> ผลอ่านที่เริ่มก่อนการเขียนจะไม่ถูกเก็บเป็นแคช
// (เดิม: อ่านค้างอยู่ + มีคนกดอัปเดตสถานะ -> ผลอ่านเก่ามาทับแคช -> หน้าเว็บ "เด้งกลับ" สถานะเดิม)
let waveCacheVersion = 0;
let waveLiveInflight = null;   // 🩹 FIX: หลายเครื่องขอพร้อมกัน ใช้การดึงชุดเดียวกัน ไม่ดึงทั้งชีตซ้ำหลายก้อนพร้อมกัน
function invalidateWaveCache() {
  waveCacheVersion++;
  waveDataCache = null;
  waveDataGzip = null;
}

function sendLiveJson(req, res, json, gz) {
  res.set('Cache-Control', 'no-store');
  res.set('Vary', 'Accept-Encoding');
  if (gz && /\bgzip\b/.test(req.headers['accept-encoding'] || '')) {
    res.status(200);
    res.set('Content-Type', 'application/json; charset=utf-8');
    res.set('Content-Encoding', 'gzip');
    // ส่งแบบ chunked (ไม่ใส่ Content-Length) เพื่อให้แถบโหลดหน้าเว็บไม่เกิน 100%
    res.write(gz);
    return res.end();
  }
  res.type('application/json').send(json);
}

// 🩹 FIX: รวบการคำนวณ Hourly_Allocation / Dashboard_Summary ไว้ทำครั้งเดียวหลังมีการอัปเดต
// (เดิมทำทันทีทุก request ทำให้ดึงทั้งชีตซ้ำ ๆ ทุก 20 วิ จน heap เต็มและเซิร์ฟเวอร์รีสตาร์ท)
const DASHBOARD_REFRESH_DELAY = 60 * 1000;
let dashboardRefreshTimer = null;
let dashboardRefreshPending = { hourly: false, summary: false };
function scheduleDashboardRefresh({ hourly = false, summary = false } = {}) {
  dashboardRefreshPending.hourly = dashboardRefreshPending.hourly || hourly;
  dashboardRefreshPending.summary = dashboardRefreshPending.summary || summary;
  if (dashboardRefreshTimer) return;
  dashboardRefreshTimer = setTimeout(async () => {
    dashboardRefreshTimer = null;
    const todo = dashboardRefreshPending;
    dashboardRefreshPending = { hourly: false, summary: false };
    if (!isSheetsDbConfigured || (!todo.hourly && !todo.summary)) return;
    await sheetLock.acquire();
    try {
      let waves = await fetchWaveDataFromSheets();
      if (todo.summary) await updateDashboardSummary(waves);
      if (todo.hourly) await updateHourlyAllocation(waves);
      waves = null;
    } catch (err) {
      console.error('❌ รีเฟรช Dashboard ขัดข้อง:', err.message);
    } finally {
      sheetLock.release();
    }
  }, DASHBOARD_REFRESH_DELAY);
}

async function buildLiveWaveJson() {
  const startVersion = waveCacheVersion;
  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: DB_SPREADSHEET_ID,
    range: 'Wave_Monitoring!A:AT',
  });
  const rows = response.data.values || [];
  if (rows.length === 0) return { json: '[]', gz: null };
  const headers = rows[0];
  const pickIdx = headers.indexOf('Planned_Pick_Date');
  const loadIdx = headers.indexOf('Planned_Load_Date');

  // 🟢 กรองส่งเฉพาะข้อมูล 7 วันล่าสุด (กรองก่อนแปลงเป็น object เพื่อประหยัดหน่วยความจำ)
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - 7);
  cutoffDate.setHours(0, 0, 0, 0);

  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const dStr = (pickIdx > -1 && row[pickIdx]) || (loadIdx > -1 && row[loadIdx]);
    if (dStr) {
      const d = new Date(dStr);
      if (!isNaN(d.getTime()) && d < cutoffDate) continue;
    }
    const obj = { _rowIndex: i + 1 };
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]] = (row[c] !== undefined && row[c] !== '') ? row[c] : null;
    }
    if (obj.Wave_Number) obj.Wave_Number = standardizeWaveId(obj.Wave_Number);
    if (obj.Total_Qty) obj.Total_Qty = parseNumericQty(obj.Total_Qty);
    obj.Allocation_Owner_Group = obj.Owner_Code || 'Other';
    result.push(obj);
  }
  const json = JSON.stringify(result);
  const gz = zlib.gzipSync(json, { level: 6 });
  if (startVersion === waveCacheVersion) {
    waveDataCache = json;
    waveDataGzip = gz;
    waveDataLastFetch = Date.now();
  }
  return { json, gz };
}

app.get('/api/waves/live', async (req, res) => {
  try {
    if (!isSheetsDbConfigured) return res.json([]);
    const now = Date.now();
    if (waveDataCache && (now - waveDataLastFetch < CACHE_TTL)) {
      return sendLiveJson(req, res, waveDataCache, waveDataGzip);
    }

    if (!waveLiveInflight) {
      waveLiveInflight = buildLiveWaveJson().finally(() => { waveLiveInflight = null; });
    }
    const { json, gz } = await waveLiveInflight;
    sendLiveJson(req, res, json, gz);
  } catch (err) {
    if (waveDataCache) return sendLiveJson(req, res, waveDataCache, waveDataGzip);
    res.status(500).json([]);
  }
});

app.post('/api/waves/update-status', async (req, res) => {
  await sheetLock.acquire(); 
  try {
    if (!isSheetsDbConfigured) return res.json({ success: true });

    const payload = req.body;
    if (!payload || payload.length === 0) return res.json({ success: true });

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    
    const rows = response.data.values;
    if (!rows || rows.length === 0) return res.json({ success: true });
    
    const headers = rows[0];
    const updateData = []; 
    const bookingColIdx = headers.indexOf('Vehicle_Booking_No');

    const getColLetter = (colIndex) => {
      let temp, letter = '';
      while (colIndex >= 0) {
        temp = colIndex % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        colIndex = (colIndex - temp) / 26 - 1;
      }
      return letter;
    };

    let triggerAllocationUpdate = false;
    const rowsByWave = buildRowIndexByWave(rows, 0);

    payload.forEach((waveUpdate) => {
      const targetWaveId = standardizeWaveId(waveUpdate.id);
      const targetBooking = (waveUpdate.originalBookingNo || '').trim().toLowerCase();

      (rowsByWave.get(targetWaveId) || []).forEach((index) => {
        const row = rows[index];
        {
          let isBookingMatch = true;
          if (targetBooking && targetBooking !== '-' && bookingColIdx > -1) {
            const rowBooking = (row[bookingColIdx] || '').trim().toLowerCase();
            if (rowBooking && rowBooking !== '-' && rowBooking !== targetBooking) {
              isBookingMatch = false;
            }
          }

          if (isBookingMatch) {
            const rowIndex = index + 1; 
            
            if (rowIndex > 1) { 
              // 🟢 บันทึกสถานะงานด่วน (Is_Urgent)
              if (waveUpdate.isUrgent !== undefined) {
                const urgentIdx = headers.indexOf('Is_Urgent');
                if (urgentIdx > -1) {
                  updateData.push({
                    range: `Wave_Monitoring!${getColLetter(urgentIdx)}${rowIndex}`,
                    values: [[String(waveUpdate.isUrgent) === 'true' ? 'TRUE' : 'FALSE']]
                  });
                }
              }

              // 🟢 บันทึกข้อมูลแผนงานที่แก้จากปุ่มรูปดินสอ ไม่ให้หายตอนรีเฟรช
              if (waveUpdate.planUpdate) {
                const planFields = {
                  Planned_Pick_Date: waveUpdate.plannedPickDate,
                  Planned_Pick_Time: waveUpdate.plannedPickTime,
                  Planned_Load_Date: waveUpdate.plannedLoadDate,
                  Planned_Load_Time: waveUpdate.plannedLoadTime,
                  Transporter: waveUpdate.transporter,
                  Vehicle_Type: waveUpdate.vehicleType,
                  Vehicle_Booking_No: waveUpdate.bookingNo,
                  License_Plate: waveUpdate.licensePlate,
                  Time_Change_Count: waveUpdate.timeChangeCount
                };
                Object.entries(planFields).forEach(([colName, val]) => {
                  const colIdx = headers.indexOf(colName);
                  if (colIdx > -1 && val !== undefined && val !== null) {
                    updateData.push({
                      range: `Wave_Monitoring!${getColLetter(colIdx)}${rowIndex}`,
                      values: [[val]]
                    });
                  }
                });
              }
              (waveUpdate.steps || []).forEach(step => {
                if (step.key === 'allocate') triggerAllocationUpdate = true;

                const capKey = step.key.charAt(0).toUpperCase() + step.key.slice(1);
                const statusColName = `Status_${capKey}`;
                const userColName = `User_${capKey}`;
                let timeColName = `Time_${capKey}`;
                
                if (step.key === 'pick') timeColName = 'Picked_Complete_Timestamp';
                if (step.key === 'check') timeColName = 'QC_Complete_Timestamp';
                if (step.key === 'truck') timeColName = 'Hist_Truck_Time';
                if (step.key === 'load') timeColName = 'Hist_Load_Time';

                const statusColIdx = headers.indexOf(statusColName);
                const userColIdx = headers.indexOf(userColName);
                const timeColIdx = headers.indexOf(timeColName);

                if (statusColIdx > -1) {
                  updateData.push({
                    range: `Wave_Monitoring!${getColLetter(statusColIdx)}${rowIndex}`,
                    values: [[step.status === 'reverted' ? 'pending' : step.status]]
                  });
                }
                
                if (userColIdx > -1) {
                  const userVal = (step.status === 'pending' || step.status === 'reverted') ? '' : (step.actionUser === '-' ? '' : step.actionUser);
                  updateData.push({
                    range: `Wave_Monitoring!${getColLetter(userColIdx)}${rowIndex}`,
                    values: [[userVal]]
                  });
                }
                
                if (timeColIdx > -1) {
                  let timeVal = '';
                  if (step.status !== 'pending' && step.status !== 'reverted' && step.actualTimestamp && step.actualTimestamp !== '-') {
                    const d = new Date(Number(step.actualTimestamp));
                    timeVal = d.toLocaleString('en-CA', { hour12: false, timeZone: 'Asia/Bangkok' }).replace(', ', 'T');
                  }
                  updateData.push({
                    range: `Wave_Monitoring!${getColLetter(timeColIdx)}${rowIndex}`,
                    values: [[timeVal]]
                  });
                }

                if (step.key === 'load') {
                  const dockColIdx = headers.indexOf('Dock_Door');
                  const loadStartColIdx = headers.indexOf('Time_Load_Start');
                  const licenseColIdx = headers.indexOf('License_Plate');

                  if (step.status === 'pending' || step.status === 'reverted') {
                    if (dockColIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(dockColIdx)}${rowIndex}`, values: [['']] });
                    if (loadStartColIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(loadStartColIdx)}${rowIndex}`, values: [['']] });
                  } else {
                    if (dockColIdx > -1 && step.dockInfo && step.dockInfo !== '-') {
                      updateData.push({ range: `Wave_Monitoring!${getColLetter(dockColIdx)}${rowIndex}`, values: [[step.dockInfo]] });
                    }
                    if (loadStartColIdx > -1 && step.doingDateObj && step.doingDateObj !== '-') {
                      const dStart = new Date(Number(step.doingDateObj));
                      const startVal = dStart.toLocaleString('en-CA', { hour12: false, timeZone: 'Asia/Bangkok' }).replace(', ', 'T');
                      updateData.push({ range: `Wave_Monitoring!${getColLetter(loadStartColIdx)}${rowIndex}`, values: [[startVal]] });
                    }
                  }
                  if (licenseColIdx > -1 && waveUpdate.licensePlate) {
                    updateData.push({ range: `Wave_Monitoring!${getColLetter(licenseColIdx)}${rowIndex}`, values: [[waveUpdate.licensePlate]] });
                  }
                }
              });
            }
          }
        }
      });
    });

    if (updateData.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: DB_SPREADSHEET_ID,
        requestBody: {
          valueInputOption: 'USER_ENTERED',
          data: updateData,
        },
      });

      invalidateWaveCache();
      if (triggerAllocationUpdate) scheduleDashboardRefresh({ hourly: true });
    }

    res.json({ success: true });
  } catch (err) {
    console.error('❌ อัปเดตสถานะขัดข้อง:', err.message);
    res.status(500).json({ success: false, message: err.toString() });
  } finally {
    sheetLock.release(); 
  }
});

let employeeCache = null;
let lastCacheTime = 0;
const CACHE_DURATION = 60 * 60 * 1000;

app.post('/api/verify-employee', async (req, res) => {
  const empId = req.body.employeeId;
  if (!empId || empId.trim() === '') {
    return res.json({ success: false, message: 'กรุณาระบุรหัสพนักงาน' });
  }

  try {
    const now = Date.now();
    const searchId = String(empId).trim();

    if (searchId === '171080') return res.json({ success: true, name: 'Jooner' });

    if (isSheetsDbConfigured) {
      if (!employeeCache || now - lastCacheTime > CACHE_DURATION) {
        try {
          const response = await sheets.spreadsheets.values.get({
            spreadsheetId: '1AWOeqhCqmBlSfGI5FWJVU4F77lDGNWBUH-TYpJeiYnI',
            range: 'บันทึกเวลาทำงาน!B25:C', 
          });
          const rows = response.data.values;
          
          if (rows && rows.length > 0) {
            employeeCache = {};
            rows.forEach((row) => {
              if (row[0] && row[1]) {
                employeeCache[String(row[0]).trim()] = String(row[1]).trim();
              }
            });
            lastCacheTime = now;
          }
        } catch (sheetErr) {}
      }
      if (employeeCache && employeeCache[searchId]) {
        return res.json({ success: true, name: employeeCache[searchId] });
      }
    }

    res.json({ success: false, message: 'ไม่พบรหัสพนักงานในฐานข้อมูล' });
  } catch (error) {
    res.status(500).json({ success: false, message: 'เกิดข้อผิดพลาด' });
  }
});

app.get('/api/version', (req, res) => res.json({ version: '1.3.1' }));
// 🟢 endpoint เบา ๆ สำหรับปลุกเซิร์ฟเวอร์ (ไม่แตะ Google Sheets)
app.get('/api/ping', (req, res) => res.type('text/plain').send('ok'));
app.get('/api/settings', (req, res) => res.json(defaultSettings));

app.post('/api/settings/save', async (req, res) => {
  try {
    const newSettings = req.body;
    if (newSettings.slas !== undefined) defaultSettings.slas = newSettings.slas;
    if (newSettings.penaltyRate !== undefined) defaultSettings.penaltyRate = newSettings.penaltyRate;
    if (newSettings.shifts !== undefined) defaultSettings.shifts = newSettings.shifts;
    if (newSettings.beans !== undefined) defaultSettings.beans = newSettings.beans;
    if (newSettings.maxLimits !== undefined) defaultSettings.maxLimits = newSettings.maxLimits;

    await saveSettingsToSheet();
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ success: false, message: 'Error' });
  }
});

// 🟢 แก้ไข bulk-insert ให้แยก Order และบังคับเติม 0
app.post('/api/waves/bulk-insert', async (req, res) => {
  await sheetLock.acquire(); 
  try {
    const sheetData = req.body; 
    if (!sheetData || sheetData.length === 0) return res.status(400).json({ success: false, message: 'ไม่พบข้อมูล' });

    if (isSheetsDbConfigured) {
      const response = await sheets.spreadsheets.values.get({
        spreadsheetId: DB_SPREADSHEET_ID,
        range: 'Wave_Monitoring!A:AT',
      });
      
      const rows = response.data.values || [];
      const headers = rows.length > 0 ? rows[0] : [];
      
      const getColLetter = (colIndex) => {
        let temp, letter = '';
        while (colIndex >= 0) {
          temp = colIndex % 26;
          letter = String.fromCharCode(temp + 65) + letter;
          colIndex = (colIndex - temp) / 26 - 1;
        }
        return letter;
      };

      // 🟢 1. เก็บค่า Row Index โดยใช้ Wave + Order Number เป็น Key หลัก
      const existingWaves = {};
      if (headers.length > 0) {
        const waveIdx = headers.indexOf('Wave_Number');
        const orderIdx = headers.indexOf('Order_Number'); 
        
        rows.forEach((r, index) => {
          if (index > 0 && r[waveIdx]) {
            const wId = standardizeWaveId(r[waveIdx]);
            const orderNo = orderIdx > -1 ? String(r[orderIdx] || '').trim() : '';
            const uniqueKey = orderNo ? `${wId}_${orderNo}` : wId; 
            
            existingWaves[uniqueKey] = index + 1; 
          }
        });
      }

      const updateData = [];
      const newRowsToAdd = [];
      const processedWavesInExcel = new Set(); 

      // 🟢 2. อ่านข้อมูลจาก Excel
      sheetData.forEach(row => {
        const waveId = standardizeWaveId(row['Wave_Number']);
        const orderNo = String(row['Order_Number'] || '').trim();
        const uniqueKey = orderNo ? `${waveId}_${orderNo}` : waveId;
        
        // 🔒 ดักไว้บนสุด: ถ้า Wave+Order นี้โดนประมวลผลไปแล้ว ให้ข้ามบรรทัดนี้ใน Excel
        if (processedWavesInExcel.has(uniqueKey)) return;
        processedWavesInExcel.add(uniqueKey);

        const existingRowIndex = existingWaves[uniqueKey];

        if (existingRowIndex) {
          // กรณีมี Wave + Order นี้ในฐานข้อมูลแล้ว -> อัปเดตข้อมูลบรรทัดเดิม
          headers.forEach((header, i) => {
            const protectedColumns = [];
            
            if (protectedColumns.includes(header) || header.startsWith('Status_') || header.startsWith('Time_') || header.startsWith('User_') || header.includes('Timestamp')) {
              return; 
            }

            if (row[header] !== undefined && row[header] !== null) {
              let cellValue = String(row[header]);
              // 🟢 បังคับเติม ' ให้ Google Sheets มองเป็น Text ป้องกันเลข 0 หาย
              if (header === 'Wave_Number') {
                  cellValue = "'" + standardizeWaveId(cellValue);
              }

              updateData.push({
                range: `Wave_Monitoring!${getColLetter(i)}${existingRowIndex}`,
                values: [[cellValue]]
              });
            }
          });
        } else {
          // ถ้าเป็นออเดอร์ใหม่ที่ไม่เคยมีในระบบ ให้สร้างบรรทัดใหม่
          const newRowData = headers.map(header => {
            if (row[header] !== undefined && row[header] !== null) {
                let cellValue = String(row[header]);
                // 🟢 บังคับเติม ' ให้ Google Sheets มองเป็น Text ป้องกันเลข 0 หาย
                if (header === 'Wave_Number') {
                    cellValue = "'" + standardizeWaveId(cellValue);
                }
                return cellValue;
            }
            return '';
          });
          newRowsToAdd.push(newRowData);
          
          // ป้องกันการแอดข้อมูลซ้ำ
          existingWaves[uniqueKey] = rows.length + newRowsToAdd.length; 
        }
      });

      if (updateData.length > 0) {
        await sheets.spreadsheets.values.batchUpdate({
          spreadsheetId: DB_SPREADSHEET_ID,
          requestBody: { valueInputOption: 'USER_ENTERED', data: updateData },
        });
      }

      if (newRowsToAdd.length > 0) {
        await sheets.spreadsheets.values.append({
          spreadsheetId: DB_SPREADSHEET_ID,
          range: 'Wave_Monitoring!A1',
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: newRowsToAdd },
        });
      }

      scheduleDashboardRefresh({ hourly: true, summary: true });
      invalidateWaveCache();
    }

    return res.json({ success: true, plannedWavesUpdated: sheetData.length, message: `นำเข้าสำเร็จ` });
  } catch (err) {
    return res.status(500).json({ success: false, message: err.message });
  } finally {
    sheetLock.release(); 
  }
});

const dockOverlay = new Map();
app.get('/api/dock/status', (req, res) => res.json(Object.fromEntries(dockOverlay)));
app.post('/api/dock/clear', (req, res) => {
  const { waveId } = req.body;
  if (waveId) dockOverlay.delete(String(waveId));
  res.json({ success: true });
});

let wms204Store = { updatedAt: null, rows: {} };
app.post('/api/wms-204/bulk', async (req, res) => {
  await sheetLock.acquire(); 
  try {
    if (!isSheetsDbConfigured) return res.json({ success: true });

    const records = req.body.records;
    if (!records || records.length === 0) return res.json({ success: true });

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    
    const rows = response.data.values;
    if (!rows || rows.length === 0) return res.json({ success: true });
    
    const headers = rows[0];
    const updateData = []; 

    const getColLetter = (colIndex) => {
      let temp, letter = '';
      while (colIndex >= 0) {
        temp = colIndex % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        colIndex = (colIndex - temp) / 26 - 1;
      }
      return letter;
    };

    const getHeaderIdx = (names) => {
      for (let name of names) {
        const idx = headers.findIndex(h => String(h).trim().toLowerCase() === name.toLowerCase());
        if (idx > -1) return idx;
      }
      return -1;
    };

    const statusIdx = getHeaderIdx(['WMS_204_Status', 'WMS_Status']);
    const allocIdx = getHeaderIdx(['WMS_204_Allocated_Qty', 'WMS_Allocated_Qty', 'Allocated_Qty']);
    const totalIdx = getHeaderIdx(['WMS_204_Total_Qty', 'WMS_Total_Qty', 'Total_Qty']);
    const displayIdx = getHeaderIdx(['WMS_204_Display_Qty', 'WMS_Display_Qty']);

    const rowsByWave = buildRowIndexByWave(rows, 0);
    records.forEach((rec) => {
      const targetWaveId = standardizeWaveId(rec.id);

      (rowsByWave.get(targetWaveId) || []).forEach((index) => {
        {
          const rowIndex = index + 1;
          if (rowIndex > 1) {
            if (statusIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(statusIdx)}${rowIndex}`, values: [[rec.status || '']] });
            if (allocIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(allocIdx)}${rowIndex}`, values: [[rec.allocQ || 0]] });
            if (totalIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(totalIdx)}${rowIndex}`, values: [[rec.totalQ || 0]] });
            if (displayIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(displayIdx)}${rowIndex}`, values: [[rec.pieces || 0]] });
          }
        }
      });
    });

    if (updateData.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: DB_SPREADSHEET_ID,
        requestBody: {
          valueInputOption: 'USER_ENTERED',
          data: updateData,
        },
      });
      
      // 🩹 FIX: ไม่ดึงทั้งชีตใหม่ทุกครั้งที่มีการอัปเดต 204 (สาเหตุหลักที่ RAM เต็ม) -> รวบไปทำทีเดียวภายหลัง
      scheduleDashboardRefresh({ hourly: true });
      invalidateWaveCache();
    }

    return res.json({ success: true, message: 'บันทึกข้อมูล 204 ลง Google Sheets สำเร็จ' });
  } catch (err) {
    return res.status(500).json({ success: false, message: err.message });
  } finally {
    sheetLock.release(); 
  }
});

// ==========================================
// 🩹 FIX: ฟังก์ชัน/ค่าคงที่ถูกเรียกใช้ตอนลบข้อมูล แต่ไม่เคยถูกประกาศไว้
// (สาเหตุที่ปุ่มลบข้อมูลกดแล้ว error / เงียบ ๆ ไม่ทำงาน)
// ==========================================
const WAVES_HEADERS = [
  'Wave_Number', 'Planned_Pick_Date', 'Planned_Pick_Time', 'Planned_Load_Date', 'Planned_Load_Time',
  'Trip_No', 'Transporter', 'Vehicle_Type', 'Vehicle_Booking_No', 'Branch_Name', 'Branch_Code',
  'Order_Number', 'Owner_Code', 'Order_Type', 'Is_HUB', 'Time_Change_Count', 'Total_Qty',
  'Status_Allocate', 'User_Allocate', 'Time_Allocate',
  'Status_Print', 'User_Print', 'Time_Print',
  'Status_Pick', 'User_Pick', 'Picked_Complete_Timestamp',
  'Status_Check', 'User_Check', 'QC_Complete_Timestamp',
  'Status_Truck', 'User_Truck', 'Hist_Truck_Time',
  'Status_Load', 'User_Load', 'Hist_Load_Time', 'Time_Load_Start', 'Dock_Door', 'License_Plate',
      'Created_At', 'Imported_At', 'Is_Urgent',
      'WMS_204_Status', 'WMS_204_Allocated_Qty', 'WMS_204_Total_Qty', 'WMS_204_Display_Qty'
    ];

function getWaveNumberNoZero(id) {
  return standardizeWaveId(id);
}

async function writeSheet(sheetName, dataArray, headers) {
  if (!isSheetsDbConfigured) return;
  const values = [
    headers,
    ...dataArray.map(row => headers.map(h => (row[h] !== undefined && row[h] !== null) ? row[h] : ''))
  ];
  await sheets.spreadsheets.values.clear({ spreadsheetId: DB_SPREADSHEET_ID, range: `${sheetName}!A1:ZZ` });
  await sheets.spreadsheets.values.update({
    spreadsheetId: DB_SPREADSHEET_ID,
    range: `${sheetName}!A1`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values },
  });
}

app.post('/api/waves/delete-id', async (req, res) => {
  await sheetLock.acquire();
  try {
    let cleanId = getWaveNumberNoZero(req.body.waveId);
    let dbWaves = await fetchWaveDataFromSheets();
    let originalLength = dbWaves.length;
    
    dbWaves = dbWaves.filter(w => getWaveNumberNoZero(w.Wave_Number) !== cleanId);
    
    if (dbWaves.length !== originalLength && isSheetsDbConfigured) {
       await writeSheet('Wave_Monitoring', dbWaves, WAVES_HEADERS);
       await updateDashboardSummary(dbWaves);
       await updateHourlyAllocation(dbWaves); 
       invalidateWaveCache();
    }
    res.json({ success: true });
  } catch (err) { 
    res.json({ success: false, message: err.toString() }); 
  } finally {
    sheetLock.release();
  }
});

app.post('/api/waves/delete', async (req, res) => {
  await sheetLock.acquire();
  try {
    const dateStr = String(req.body.dateStr || '').trim();
    let dbWaves = await fetchWaveDataFromSheets();
    let originalLength = dbWaves.length;
    
    dbWaves = dbWaves.filter((w) => String(w.Planned_Pick_Date).slice(0, 10) !== dateStr);
    
    if (dbWaves.length !== originalLength && isSheetsDbConfigured) {
       await writeSheet('Wave_Monitoring', dbWaves, WAVES_HEADERS);
       await updateDashboardSummary(dbWaves);
       await updateHourlyAllocation(dbWaves); 
       invalidateWaveCache();
    }
    res.json({ success: true });
  } catch (err) { 
    res.json({ success: false, message: err.toString() }); 
  } finally {
    sheetLock.release();
  }
});

let last204TimeStr = 'ยังไม่ได้อัปเดต';
app.post('/api/update-204-time', async (req, res) => {
  defaultSettings.last204Time = req.body.time || new Date().toLocaleString('th-TH', { timeZone: 'Asia/Bangkok', day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
  try {
    fs.writeFileSync(path.join(__dirname, 'settings.json'), JSON.stringify(defaultSettings, null, 4), 'utf8');
  } catch(e) {}
  await saveSettingsToSheet(); 
  res.json({ success: true, time: defaultSettings.last204Time });
});

app.get('/api/last-204-time', (req, res) => {
  res.json({ time: defaultSettings.last204Time || 'ยังไม่ได้อัปเดต' });
});

// ==========================================
// 🚚 ระบบซิงค์สถานะรถอัตโนมัติจากชีต TMS Status
// ==========================================
const TMS_SPREADSHEET_ID = '1jOnJnnwlWZ491FEAFXAMgc7BftssHZcZp8x17LOQj6k';
const TMS_SHEET_NAME = 'TMS Status';

// แปลงวันที่ (เช่น 25-11-2026) + เวลา (เช่น 1:31) เป็นรูปแบบมาตรฐานของระบบ
function parseTmsDateTime(dateStr, timeStr) {
  if (!dateStr) return '';
  const dClean = String(dateStr).trim();
  let yyyy, mm, dd;

  const parts = dClean.split(/[-/]/);
  if (parts.length === 3) {
    if (parts[0].length === 4) {
      [yyyy, mm, dd] = parts;
    } else {
      [dd, mm, yyyy] = parts;
    }
    let yNum = parseInt(yyyy, 10);
    if (yNum < 100) yNum += 2000;
    if (yNum > 2500) yNum -= 543;

    let hh = '00', min = '00', ss = '00';
    if (timeStr) {
      const tParts = String(timeStr).trim().split(':');
      hh = String(parseInt(tParts[0], 10) || 0).padStart(2, '0');
      min = String(parseInt(tParts[1], 10) || 0).padStart(2, '0');
      ss = String(parseInt(tParts[2], 10) || 0).padStart(2, '0');
    }
    return `${yNum}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}T${hh}:${min}:${ss}`;
  }
  return '';
}

// ดึงเลข Wave (5–10 หลัก) ออกจากข้อความที่มีตัวหนังสือ/วันที่ปน เช่น "Wave 68174 เปิดใหม่ วันที่ 04/12/26..."
function extractWaveIdsFromTmsText(text) {
  if (!text) return [];
  const matches = String(text).match(/(?<!\d)\d{5,10}(?!\d)/g) || [];
  return [...new Set(matches.map(m => standardizeWaveId(m)))];
}

async function syncTmsStatusFromSheet() {
  if (!isSheetsDbConfigured) return { updatedCount: 0 };
  await sheetLock.acquire();
  try {
    const tmsRes = await sheets.spreadsheets.values.get({
      spreadsheetId: TMS_SPREADSHEET_ID,
      range: `'${TMS_SHEET_NAME}'!A4:L`,
    });
    const tmsRows = tmsRes.data.values || [];
    if (tmsRows.length === 0) return { updatedCount: 0 };

    const waveStatusMap = {}; // { '0000068353': { level: 1|2, ata: '...', atd: '...' } }

    tmsRows.forEach(row => {
      const waveCol = row[0] || '';
      const branchCode = String(row[5] || '').trim().toUpperCase(); // ช่อง F: รหัสสาขา
      const statusText = String(row[7] || '').trim();               // ช่อง H: สถานะ
      const ataDate = String(row[8] || '').trim();                  // ช่อง I: วันที่ ATA
      const ataTime = String(row[9] || '').trim();                  // ช่อง J: เวลา ATA
      const atdDate = String(row[10] || '').trim();                 // ช่อง K: วันที่ ATD
      const atdTime = String(row[11] || '').trim();                 // ช่อง L: เวลา ATD

      // 🟢 อ่านเฉพาะแถว PTDC (PTG Distribution Center) เท่านั้น ไม่ยุ่งกับแถวสาขาอื่น
      if (!waveCol || branchCode !== 'PTDC' || !statusText) return;

      const hasAta = ataDate && ataDate !== '-' && ataTime && ataTime !== '-';
      const hasAtd = atdDate && atdDate !== '-' && atdTime && atdTime !== '-';
      const parsedAta = hasAta ? parseTmsDateTime(ataDate, ataTime) : '';
      const parsedAtd = hasAtd ? parseTmsDateTime(atdDate, atdTime) : '';

      let level = 0;
      const isLoadedStatus = statusText.includes('ขึ้นสินค้าแล้ว') || statusText.includes('ส่งสำเร็จ');
      const isArrivedStatus = statusText.includes('ถึงจุดที่ 1') || isLoadedStatus;

      // 🟢 ถ้า "ขึ้นสินค้าแล้ว" หรือ "ส่งสำเร็จ" และช่อง K + L มีวันเวลาครบ -> ถือว่าโหลดเสร็จ (level 2)
      if (isLoadedStatus && parsedAtd) {
        level = 2;
      } else if (isArrivedStatus) {
        // 🟢 ถ้าแค่ "ถึงจุดที่ 1" (หรือยังไม่มีเวลา K/L) -> ถือว่าแค่รับรถเข้า (level 1)
        level = 1;
      }
      if (level === 0) return;

      const waveIds = extractWaveIdsFromTmsText(waveCol);
      waveIds.forEach(wId => {
        if (!waveStatusMap[wId]) {
          waveStatusMap[wId] = { level, ata: parsedAta, atd: parsedAtd };
        } else {
          if (level > waveStatusMap[wId].level) waveStatusMap[wId].level = level;
          if (parsedAta && !waveStatusMap[wId].ata) waveStatusMap[wId].ata = parsedAta;
          if (parsedAtd && !waveStatusMap[wId].atd) waveStatusMap[wId].atd = parsedAtd;
        }
      });
    });

    if (Object.keys(waveStatusMap).length === 0) return { updatedCount: 0 };

    const dbRes = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    const dbRows = dbRes.data.values || [];
    if (dbRows.length <= 1) return { updatedCount: 0 };

    const headers = dbRows[0];
    const getColLetter = (colIndex) => {
      let temp, letter = '';
      while (colIndex >= 0) {
        temp = colIndex % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        colIndex = (colIndex - temp) / 26 - 1;
      }
      return letter;
    };

    const waveIdx = headers.indexOf('Wave_Number');
    const stTruckIdx = headers.indexOf('Status_Truck');
    const uTruckIdx = headers.indexOf('User_Truck');
    const tTruckIdx = headers.indexOf('Hist_Truck_Time');
    const stLoadIdx = headers.indexOf('Status_Load');
    const uLoadIdx = headers.indexOf('User_Load');
    const tLoadIdx = headers.indexOf('Hist_Load_Time');

    const nowThaiIso = new Date().toLocaleString('en-CA', { hour12: false, timeZone: 'Asia/Bangkok' }).replace(', ', 'T');
    const nowIsoLog = new Date().toISOString();
    const updateData = [];
    const updatedWavesSet = new Set();
    const logRows = [];
    const loggedActions = new Set();

    dbRows.forEach((row, idx) => {
      if (idx === 0 || !row[waveIdx]) return;
      const wId = standardizeWaveId(row[waveIdx]);
      const tmsInfo = waveStatusMap[wId];
      if (!tmsInfo) return;

      const rowIndex = idx + 1;
      const curTruckStatus = String(row[stTruckIdx] || '').trim().toLowerCase();
      const curLoadStatus = String(row[stLoadIdx] || '').trim().toLowerCase();

      // อัปเดต 3. รับรถเข้า
      if (tmsInfo.level >= 1 && curTruckStatus !== 'done') {
        if (stTruckIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(stTruckIdx)}${rowIndex}`, values: [['done']] });
        if (uTruckIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(uTruckIdx)}${rowIndex}`, values: [['TMS (Auto)']] });
        if (tTruckIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(tTruckIdx)}${rowIndex}`, values: [[tmsInfo.ata || nowThaiIso]] });
        updatedWavesSet.add(wId);

        const logKey = `${wId}_truck`;
        if (!loggedActions.has(logKey)) {
          loggedActions.add(logKey);
          logRows.push([nowIsoLog, 'TMS (Auto)', wId, 'เสร็จสิ้น: รับรถเข้า (ซิงค์อัตโนมัติจาก TMS)']);
        }
      }

      // อัปเดต 4. จัดการโหลด (เฉพาะเมื่อแถว PTDC ขึ้นสินค้าแล้ว/ส่งสำเร็จ และมีวันเวลา K+L ครบ)
      if (tmsInfo.level >= 2 && curLoadStatus !== 'done') {
        if (stLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(stLoadIdx)}${rowIndex}`, values: [['done']] });
        if (uLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(uLoadIdx)}${rowIndex}`, values: [['TMS (Auto)']] });
        if (tLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(tLoadIdx)}${rowIndex}`, values: [[tmsInfo.atd || nowThaiIso]] });
        updatedWavesSet.add(wId);

        const logKey = `${wId}_load`;
        if (!loggedActions.has(logKey)) {
          loggedActions.add(logKey);
          logRows.push([nowIsoLog, 'TMS (Auto)', wId, 'เสร็จสิ้น: โหลดเสร็จ (ซิงค์อัตโนมัติจาก TMS)']);
        }
      }
    });

    if (updateData.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: DB_SPREADSHEET_ID,
        requestBody: { valueInputOption: 'USER_ENTERED', data: updateData },
      });

      if (logRows.length > 0) {
        await sheets.spreadsheets.values.append({
          spreadsheetId: DB_SPREADSHEET_ID,
          range: 'System_Logs!A:D',
          valueInputOption: 'USER_ENTERED',
          insertDataOption: 'INSERT_ROWS',
          requestBody: { values: logRows },
        });
      }

      invalidateWaveCache();
      console.log(`✅ ซิงค์ TMS สำเร็จ อัปเดตสถานะอัตโนมัติ ${updatedWavesSet.size} Waves (บันทึก Log ${logRows.length} รายการ)`);
    }

    return { updatedCount: updatedWavesSet.size };
  } catch (err) {
    console.error('❌ ซิงค์ TMS ขัดข้อง:', err.message);
    throw err;
  } finally {
    sheetLock.release();
  }
}

// 🧹 API ล้างสถานะ 4 (โหลดเสร็จ) เฉพาะรายการที่ TMS (Auto) เคยบันทึกไว้
app.get('/api/clear-tms-load', async (req, res) => {
  await sheetLock.acquire();
  try {
    if (!isSheetsDbConfigured) return res.json({ success: false, message: 'ยังไม่ได้เชื่อมต่อ Sheets' });

    const dbRes = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    const dbRows = dbRes.data.values || [];
    if (dbRows.length <= 1) return res.json({ success: true, clearedRows: 0 });

    const headers = dbRows[0];
    const getColLetter = (colIndex) => {
      let temp, letter = '';
      while (colIndex >= 0) {
        temp = colIndex % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        colIndex = (colIndex - temp) / 26 - 1;
      }
      return letter;
    };

    const stLoadIdx = headers.indexOf('Status_Load');
    const uLoadIdx = headers.indexOf('User_Load');
    const tLoadIdx = headers.indexOf('Hist_Load_Time');

    const updateData = [];
    let clearedRows = 0;

    dbRows.forEach((row, idx) => {
      if (idx === 0) return;
      const loadUser = String(row[uLoadIdx] || '').trim();
      if (loadUser === 'TMS (Auto)') {
        const rowIndex = idx + 1;
        if (stLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(stLoadIdx)}${rowIndex}`, values: [['pending']] });
        if (uLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(uLoadIdx)}${rowIndex}`, values: [['']] });
        if (tLoadIdx > -1) updateData.push({ range: `Wave_Monitoring!${getColLetter(tLoadIdx)}${rowIndex}`, values: [['']] });
        clearedRows++;
      }
    });

    if (updateData.length > 0) {
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: DB_SPREADSHEET_ID,
        requestBody: { valueInputOption: 'USER_ENTERED', data: updateData },
      });
      invalidateWaveCache();
    }

    res.json({ success: true, message: `ล้างสถานะโหลดของ TMS (Auto) เรียบร้อยแล้ว ${clearedRows} แถว`, clearedRows });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  } finally {
    sheetLock.release();
  }
});

app.post('/api/sync-tms-sheet', async (req, res) => {
  try {
    const result = await syncTmsStatusFromSheet();
    res.json({ success: true, message: `ซิงค์ TMS สำเร็จ อัปเดต ${result.updatedCount} Wave`, updatedCount: result.updatedCount });
  } catch (err) {
    res.status(500).json({ success: false, message: 'ซิงค์ TMS ไม่สำเร็จ: ' + err.message });
  }
});

setTimeout(() => syncTmsStatusFromSheet().catch(() => {}), 15000);
setInterval(() => syncTmsStatusFromSheet().catch(() => {}), 5 * 60 * 1000);

app.get(/.*/, (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// ==========================================
// 📊 อัปเดต Dashboard ลงชีตทุก 1 ชั่วโมง (ประหยัดทรัพยากร)
// ==========================================
setInterval(async () => {
  await sheetLock.acquire();
  try {
    if (isSheetsDbConfigured) {
      console.log('📊 กำลังอัปเดตข้อมูล Dashboard ลง Sheets ประจำชั่วโมง...');
      const currentWaves = await fetchWaveDataFromSheets();
      await updateDashboardSummary(currentWaves);
      await updateHourlyAllocation(currentWaves);
      console.log('✅ อัปเดต Dashboard เสร็จสิ้น');
    }
  } catch (err) {
    console.error('❌ เกิดข้อผิดพลาดในการอัปเดต Dashboard ประจำชั่วโมง:', err.message);
  } finally {
    sheetLock.release();
  }
}, 60 * 60 * 1000); // 60 * 60 * 1000 = 1 ชั่วโมง

// ==========================================
// 🗑️ API พิเศษ: สั่งล้างถังขยะของ Service Account (Bot)
// ==========================================
app.get('/api/clear-bot-trash', async (req, res) => {
  try {
    if (!drive) return res.json({ success: false, message: 'Google Drive API ยังไม่ได้เชื่อมต่อ' });
    
    // สั่งให้บอทล้างถังขยะของตัวเอง
    await drive.files.emptyTrash();
    
    res.json({ 
      success: true, 
      message: 'ล้างถังขยะของบอทเรียบร้อยแล้ว! พื้นที่กลับมาว่างพร้อมใช้งานครับ' 
    });
  } catch (err) {
    res.status(500).json({ success: false, message: 'เกิดข้อผิดพลาด: ' + err.message });
  }
});

app.listen(port, () =>
  console.log(`🚀 V2 Server is running on port ${port}`)
);

// ==========================================
// ⏰ กันเว็บหลับ (Render Free จะหลับเมื่อไม่มีคนเข้า 15 นาที -> ซิงค์ TMS / Dashboard หยุดทำงาน)
// ปิงตัวเองทุก 10 นาที: เปิด 24 ชม. ทั้งเดือน ≈ 744 ชม. < โควต้าฟรี 750 ชม.
// ⚠️ ใช้ได้เมื่อมีเว็บ Free แค่ 1 ตัวในบัญชีเท่านั้น (ถ้ามีหลายตัวชั่วโมงจะใช้ร่วมกันและหมดก่อนสิ้นเดือน)
// ปิดได้โดยตั้ง Environment Variable: KEEP_AWAKE=false
// ==========================================
const SELF_URL = process.env.RENDER_EXTERNAL_URL; // Render ใส่ค่านี้ให้อัตโนมัติ
if (SELF_URL && process.env.KEEP_AWAKE !== 'false' && typeof fetch === 'function') {
  setInterval(() => {
    fetch(`${SELF_URL}/api/ping`, { signal: AbortSignal.timeout(20000) })
      .catch((err) => console.warn('⚠️ ปิงกันเว็บหลับไม่สำเร็จ:', err.message));
  }, 10 * 60 * 1000);
  console.log(`⏰ เปิดระบบกันเว็บหลับ: ปิง ${SELF_URL}/api/ping ทุก 10 นาที`);
}

// ==========================================
// 🧹 ฟังก์ชัน Backup แยกข้อมูลตามวันที่ (เวอร์ชั่นแก้เว็บค้าง + มีเซฟตี้)
// 🩹 FIX: เปลี่ยนจากสร้างไฟล์ใหม่ใน Google Drive (Service Account ไม่มีโควต้าของตัวเอง
// ทำให้เจอ "storage quota exceeded" เสมอ) → เขียนเป็นแท็บใหม่ในสเปรดชีตสำรองที่มีคนเป็นเจ้าของอยู่แล้ว
// (แชร์สิทธิ์ Editor ให้บอท) ซึ่งไม่กินโควต้า Drive ของบอทเลย
// ==========================================
// ⚠️ ต้องแทนที่ค่านี้ด้วย Spreadsheet ID ของสเปรดชีตสำรองที่สร้างขึ้น (ดูจาก URL ช่วงหลัง /d/ ก่อน /edit)
const BACKUP_SPREADSHEET_ID = '1nJLuSDrmY1HhRNuQ6ga0WsIoGtx6uL_ITPEY8ohVGKc';

async function backupAndCleanOldWaves() {
  if (!isSheetsDbConfigured) return;
  console.log('🔄 กำลังตรวจสอบและแยกข้อมูลที่เก่ากว่า 7 วันไปเก็บที่สเปรดชีตสำรอง...');

  // 1. ดึงข้อมูลจาก Sheets
  await sheetLock.acquire();
  let rows, headers, pickDateIdx;
  try {
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: DB_SPREADSHEET_ID,
      range: 'Wave_Monitoring!A:AT',
    });
    rows = response.data.values;
  } catch (err) {
    console.error('❌ อ่านข้อมูลเพื่อ Backup ไม่สำเร็จ:', err.message);
    sheetLock.release();
    return;
  }
  
  sheetLock.release(); 

  if (!rows || rows.length <= 1) return;

  headers = rows[0];
  pickDateIdx = headers.indexOf('Planned_Pick_Date');
  if (pickDateIdx === -1) return;

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - 7);
  cutoffDate.setHours(0, 0, 0, 0);
  
  const backupGroups = {}; 

  // จัดกลุ่มข้อมูล
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const dateStr = row[pickDateIdx];
    let rowDate = null;
    
    if (dateStr) rowDate = new Date(dateStr);
    
    if (rowDate && !isNaN(rowDate.getTime()) && rowDate < cutoffDate) {
       const dKey = rowDate.toISOString().split('T')[0]; 
       if (!backupGroups[dKey]) backupGroups[dKey] = [headers];
       backupGroups[dKey].push(row);
    }
  }
  rows = null; // คืนหน่วยความจำระหว่างรออัปโหลด Backup

  const datesToBackup = Object.keys(backupGroups);
  if (datesToBackup.length > 0) {
    
    let allUploadsSuccess = true;

    // 2. เขียนแท็บใหม่ลงสเปรดชีตสำรอง (แทนการสร้างไฟล์ใหม่ใน Drive)
    for (const dKey of datesToBackup) {
      const tabName = `Backup_${dKey}`;
      try {
        try {
          await sheets.spreadsheets.batchUpdate({
            spreadsheetId: BACKUP_SPREADSHEET_ID,
            requestBody: { requests: [{ addSheet: { properties: { title: tabName } } }] }
          });
        } catch (e) {} // มีแท็บนี้อยู่แล้ว (เช่นรันซ้ำ) ก็ข้ามไปเขียนทับข้อมูลต่อได้เลย

        await sheets.spreadsheets.values.update({
          spreadsheetId: BACKUP_SPREADSHEET_ID,
          range: `${tabName}!A1`,
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: backupGroups[dKey] },
        });

        console.log(`✅ บันทึก Backup ของวันที่ ${dKey} ลงสเปรดชีตสำรองสำเร็จ`);
      } catch (uploadErr) {
        console.error(`❌ บันทึก Backup วันที่ ${dKey} ไม่สำเร็จ:`, uploadErr.message);
        allUploadsSuccess = false;
      }
    }

    // 3. ระบบเซฟตี้: ลบข้อมูลเก่าทิ้ง ก็ต่อเมื่ออัปโหลดผ่านหมดเท่านั้น
    if (allUploadsSuccess === true) {
      await sheetLock.acquire();
      try {
        // 🩹 FIX: อ่านข้อมูลใหม่อีกรอบภายใต้ lock ก่อนเขียนทับ
        // (เดิมใช้ข้อมูลที่อ่านไว้ก่อนอัปโหลด Backup -> สถานะที่มีคนกดระหว่างนั้นถูกเขียนทับหาย "เด้งกลับ")
        const freshRes = await sheets.spreadsheets.values.get({
          spreadsheetId: DB_SPREADSHEET_ID,
          range: 'Wave_Monitoring!A:AT',
        });
        const freshRows = freshRes.data.values || [];
        const freshKeep = [headers];
        for (let i = 1; i < freshRows.length; i++) {
          const row = freshRows[i];
          const dStr = row[pickDateIdx];
          const rd = dStr ? new Date(dStr) : null;
          if (rd && !isNaN(rd.getTime()) && rd < cutoffDate) continue;
          // เติมช่องว่างให้ครบทุกคอลัมน์ เพื่อเขียนทับข้อมูลเก่าในแถวนั้นได้หมด
          const padded = row.slice();
          while (padded.length < headers.length) padded.push('');
          freshKeep.push(padded);
        }
        // เขียนข้อมูลที่เก็บไว้ก่อน แล้วค่อยล้างแถวที่เหลือด้านล่าง (ไม่ล้างทั้งชีตก่อน กันข้อมูลหายถ้าเขียนไม่สำเร็จ)
        await sheets.spreadsheets.values.update({
          spreadsheetId: DB_SPREADSHEET_ID,
          range: 'Wave_Monitoring!A1',
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: freshKeep },
        });
        if (freshRows.length > freshKeep.length) {
          await sheets.spreadsheets.values.clear({
            spreadsheetId: DB_SPREADSHEET_ID,
            range: `Wave_Monitoring!A${freshKeep.length + 1}:ZZ`,
          });
        }

        console.log('✅ เคลียร์ข้อมูลเก่าใน Wave_Monitoring เรียบร้อย');
        invalidateWaveCache();
      } catch (clearErr) {
        console.error('❌ เคลียร์ข้อมูลเก่าไม่สำเร็จ:', clearErr.message);
      } finally {
        sheetLock.release();
      }
    } else {
      console.log('⚠️ ยกเลิกการลบข้อมูลเก่าใน Sheet เนื่องจากอัปโหลดไฟล์ลง Drive ไม่สำเร็จ');
    }

  } else {
    console.log('✅ ไม่มีข้อมูลเก่าเกิน 7 วันที่ต้อง Backup');
  }
} 

// 🟢 หน่วงเวลาให้ทำ Backup หลังจากเปิดเซิร์ฟเวอร์ 5 นาที
setTimeout(backupAndCleanOldWaves, 300000);

// 🟢 สั่งให้ทำงานอัตโนมัติทุกๆ 1 วัน
setInterval(backupAndCleanOldWaves, 86400000);
