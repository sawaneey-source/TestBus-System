// ============================================================
//  DAILY FLEET MASTER — Code.gs
//  เชื่อมต่อกับ Sheet "ผังที่นั่ง" (กรกฎาคม 2569)
// ============================================================

// ════════════════════════════════════════════════════════════
//  onEdit TRIGGER — Auto สีเขียวเมื่อพิมพ์ชื่อลงในที่นั่ง
// ════════════════════════════════════════════════════════════
function onEdit(e) {
  if (!e || !e.range) return; // Prevent error if run manually from editor
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_SEAT_PLAN) return;

  const cell = e.range;
  const row = cell.getRow();
  const col = cell.getColumn();
  const value = cell.getValue();

  // 1. ตรวจสอบว่าเป็นส่วนของผังที่นั่งหรือไม่ (แถว 5-13, 17-25, ...)
  const relativeRow = (row - PLAN_HEADER_ROWS - OFF_SEATS_START - 1) % ROWS_PER_DAY;
  if (relativeRow < 0 || relativeRow >= 9) return; 

  // 2. ตรวจสอบคอลัมน์ (ต้องเป็น A, B, C, D ของ Slot ใด Slot หนึ่ง)
  let isSeatCol = false;
  for (let s = 0; s < 6; s++) {
    const hStart = HATYAI_START_COL + (s * SLOT_WIDTH);
    const pStart = PHUKET_START_COL + (s * SLOT_WIDTH);
    const validCols = [hStart, hStart + 1, hStart + 3, hStart + 4, pStart, pStart + 1, pStart + 3, pStart + 4];
    if (validCols.includes(col)) { isSeatCol = true; break; }
  }
  if (!isSeatCol) return;

  // 3. เปลี่ยนสีตามค่าที่กรอก
  if (value && value.toString().trim() !== "") {
    cell.setBackground(COLOR_PREBOOK)
        .setFontColor('#ffffff')
        .setFontWeight('bold');
  } else {
    cell.setBackground(null)
        .setFontColor('#94a3b8')
        .setFontWeight('normal');
  }
}

// ── Sheet Names ──────────────────────────────────────────────
const SHEET_SEAT_PLAN = "ผังที่นั่ง";
const SHEET_LOG       = "Log_ตั๋วสากล";
const SHEET_CONFIG    = "Config_ราคา";
const SHEET_TRIPS     = "รายการเที่ยว";
const SHEET_CUST      = "ข้อมูลลูกค้า";
const ADMIN_PIN       = "1234"; // รหัสผ่านสำหรับแก้ไขหรือยกเลิก (เปลี่ยนได้ที่นี่)

// ── Constants ──────────────────────────────────────────────
const PLAN_HEADER_ROWS = 2;         // แถว Header (Row 1-2) ก่อนเริ่มข้อมูลวัน
const ROWS_PER_DAY     = 12;        // 1 วัน = 12 แถว
const OFF_BUS_INFO     = 0;         // อยู่ Row 3 (startRow)
const OFF_PHONE_TIME   = 1;         // อยู่ Row 4 (startRow + 1)
const OFF_SEATS_START  = 2;         // เริ่มที่นั่ง Row 5 (startRow + 2)
const OFF_DAY_SEP      = 11;        // แถวสีน้ำเงินคั่นวัน

// ── สี ──────────────────────────────────────────────────────
const COLOR_PREBOOK  = "#22c55e";   // เขียว = จองแล้ว (กรอกชื่อในชีทเอง)
const COLOR_CONFIRM  = "#3b82f6";   // ฟ้า   = ยืนยันแล้ว (ผ่านเว็บ)
const COLOR_VACANT   = "#ffffff";   // ขาว   = ว่าง
const COLOR_STAIR    = "#2563eb";   // บันไดกลาง

// ── Column Structure ─────────────────────────────────────────
const SLOT_WIDTH = 6;  // แต่ละ Slot กว้าง 6 คอลัมน์ (A,B,gap,C,D,sep)

const HATYAI_START_COL = 2;  // Column B
const HATYAI_TIMES     = ["09:00", "12:40", "14:00", "16:00", "22:00", "รอบเสริม"];

const PHUKET_START_COL = 38; 
const PHUKET_TIMES     = ["07:45", "09:45", "11:45", "14:00", "22:30", "รอบเสริม"];

// ── ฟังก์ชันช่วย ─────────────────────────────────────────────
function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// หา startRow ของวันใน Sheet (day = 1-31)
function getDayStartRow(day) {
  return PLAN_HEADER_ROWS + 1 + (day - 1) * ROWS_PER_DAY;
}

// หา startCol ของ Slot (slotIndex = 0,1,2,...)
function getSlotStartCol(station, slotIndex) {
  const baseCol = (station === 'phuket') ? PHUKET_START_COL : HATYAI_START_COL;
  return baseCol + slotIndex * SLOT_WIDTH;
}

// ── doGet ────────────────────────────────────────────────────
function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || 'dashboard';
  if (page === 'ticket') {
    const template = HtmlService.createTemplateFromFile('ticket');
    template.payload = (e && e.parameter && e.parameter.d) || '';
    return template.evaluate()
      .setTitle('พิมพ์ตั๋วโดยสาร')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (page === 'manifest') {
    const template = HtmlService.createTemplateFromFile('manifest');
    template.payload = (e && e.parameter && e.parameter.d) || '';
    return template.evaluate()
      .setTitle('พิมพ์ใบผังที่นั่ง (Trip Manifest)')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (page === 'manual' || page === 'manual_ticket') {
    const template = HtmlService.createTemplateFromFile('manual_ticket');
    template.id = (e && e.parameter && e.parameter.id) || '';
    return template.evaluate()
      .setTitle('ออกตั๋วแมนนวล')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (page === 'print') {
    return HtmlService.createTemplateFromFile('print')
      .evaluate()
      .setTitle('ใบบันทึกเที่ยวรถ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const template = HtmlService.createTemplateFromFile('index');
  template.page = page;
  return template.evaluate()
    .setTitle('ระบบบันทึกการขนส่ง')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ════════════════════════════════════════════════════════════
//  READ — ดึงข้อมูลจาก Sheet ผังที่นั่ง
// ════════════════════════════════════════════════════════════

function getSeatMap(day, month, year, station, slotIndex) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName(SHEET_SEAT_PLAN);
    if (!sheet) return { success: false, error: 'ไม่พบ Sheet: ' + SHEET_SEAT_PLAN };

    const startRow = getDayStartRow(day);
    const startCol = getSlotStartCol(station, slotIndex);

    // ตำแหน่งตามใบงานออนไลน์ (Verified Precisely)
    // BUS_NO: B(startCol) + C(startCol+1)
    const busNoPart1 = sheet.getRange(startRow,  startCol).getDisplayValue();
    const busNoPart2 = sheet.getRange(startRow,  startCol + 1).getDisplayValue();
    const busNo = (busNoPart1 + busNoPart2).trim() || '-';
    
    // พขร (DRIVER/PHONE): อยู่ในเซลล์รวม D:F (startCol+2)
    // สูตรในชีทคือ นายหัวน้อย\n098...
    const driverRaw = sheet.getRange(startRow, startCol + 2).getDisplayValue() || '-';
    
    // เวลาออก (TIME): เลื่อนไปอยู่ที่คอลัมน์ F (startCol+4) เพราะ E คือคำว่า "เวลา"
    const timeValue = sheet.getRange(startRow + 1, startCol + 4).getDisplayValue() || '-';

    // แยกชื่อกับเบอร์โทรที่ดึงมาจากสูตร (ใช้ \n เป็นตัวคั่น)
    let driverName = driverRaw;
    let driverPhone = '-';
    if (driverRaw.includes('\n')) {
      const parts = driverRaw.split('\n');
      driverName = parts[0].trim();
      driverPhone = parts[1].trim();
    } else if (driverRaw.match(/\d{9,10}/)) {
      driverPhone = driverRaw.match(/\d{9,10}/)[0];
      driverName = driverRaw.replace(driverPhone, '').trim();
    }

    const timeLabel = (station === 'phuket' ? PHUKET_TIMES : HATYAI_TIMES)[slotIndex];
    const originLabel = (station === 'phuket' ? 'ภูเก็ต' : 'หาดใหญ่');
    const dateStr = `${day}/${month}/${year}`;

    // --- ดึง Metadata จาก Log_ตั๋วสากล (Smart Lookup 3.0) ---
    const logDataMap = {};
    const logSheet = ss.getSheetByName(SHEET_LOG);
    if (logSheet) {
      const logs = logSheet.getDataRange().getValues();
      const normalize = (val) => val.toString().replace(/^0/, '').trim().toUpperCase();
      const targetTimeNorm   = normalize(timeLabel);
      const targetDateSimple = day + "/" + month; 

      for (let i = logs.length - 1; i >= 1; i--) {
        const row = logs[i];
        if (!row[2] || !row[7]) continue;

        const logDateStr = normalize(row[2]); 
        const logOrigin  = normalize(row[3]);
        const logTime    = normalize(row[6]);
        const logSeat    = normalize(row[7]);

        const isDateMatch = logDateStr.includes(targetDateSimple) || logDateStr.includes(day + "/" + (month < 10 ? '0'+month : month));
        const isOriginMatch = (logOrigin === normalize(originLabel));
        const isTimeMatch = (logTime === targetTimeNorm);

        if (isDateMatch && isOriginMatch && isTimeMatch) {
          if (!logDataMap[logSeat]) {
            logDataMap[logSeat] = {
              ticketId: row[0]  || '',
              dest:     row[4]  || '',
              boarding: row[5]  || '',
              price:    row[10] || '',
              phone:    row[15] || '',
              paymentType: row[11] || 'cash'
            };
          }
        }
      }
    }

    // --- ดึงข้อมูลจาก Sheet พักข้อมูล (Dashboard_Temp_Log) ถูกลบออกแล้ว ---


    // --- ดึงข้อมูลเสริมจาก 'ข้อมูลลูกค้า' (Source of Truth) ---
    const custSheet = ss.getSheetByName('ข้อมูลลูกค้า');
    if (custSheet) {
      const custData = custSheet.getDataRange().getValues(); // ใช้ getValues สำหรับการคำนวณวันเวลา
      const now = new Date().getTime();

      for (let i = custData.length - 1; i >= 1; i--) {
        const row = custData[i];
        if (!row[4] || !row[9]) continue; 

        // ตรวจสอบการหมดเวลาของ LOCKED
        if (row[21] === "LOCKED" && row[22]) {
          const expireTime = new Date(row[22]).getTime();
          if (now > expireTime) {
            // หมดเวลา! คืนที่นั่งในผังรถ
            const startRowLoc = getDayStartRow(day);
            const startColLoc = getSlotStartCol(station, slotIndex);
            const seatIdLoc = row[9].toString().trim();
            const seatPos = _getSeatCellPos(seatIdLoc, startRowLoc, startColLoc);
            if (seatPos) {
              sheet.getRange(seatPos.row, seatPos.col).setBackground(null).setValue('').setFontWeight('normal');
            }
            // มาร์คสถานะในฐานข้อมูล
            custSheet.getRange(i + 1, 22).setValue("EXPIRED");
            continue; // ไม่ต้องดึงข้อมูลนี้เข้า Map
          }
        }

        const normalize = (val) => val.toString().trim().toUpperCase();
        const logDateStr = Utilities.formatDate(new Date(row[4]), "GMT+7", "d/M");
        const targetDateStr = day + "/" + month;
        
        const logTime    = normalize(row[8]);
        const logOrigin  = normalize(row[5]);
        const targetOrigin = normalizeLocation(originLabel).toUpperCase();
        const targetTime   = normalizeTime(timeLabel).toUpperCase();

        if (logDateStr.includes(targetDateStr) && logTime.includes(targetTime) && logOrigin.includes(targetOrigin)) {
          const logSeatsRaw = row[9] ? row[9].toString().split(/[\s,]+/) : [];
          const logSeats = logSeatsRaw.map(s => normalize(s).replace(/^0/, '')).filter(s => s !== '');
          
          logSeats.forEach(logSeat => {
            if (logSeat && !logDataMap[logSeat]) {
              logDataMap[logSeat] = {
                ticketId: row[0]  || '',
                name:     row[1]  || '',
                phone:    row[2]  || '',
                dest:     row[6]  || '',
                boarding: row[7]  || '',
                price:    row[12] || '',
                time:     row[8]  || '',
                paymentType: 'cash',
                issuedBy: row[18] || '',
                allSeats: row[9]  || '',
                gender:   row[20] || '',
                status:   row[21] || 'ACTIVE',
                expireTime: row[22] || ''
              };
            }
          });
        }
      }
    }

    const seats = {};
    const seatIds = ['A','B','C','D'];
    const seatCols = [startCol, startCol + 1, startCol + 3, startCol + 4]; // B, C, E, F

    for (let r = 1; r <= 9; r++) {
      let rowNum;
      let isStairRow = false;
      if (r <= 4) rowNum = startRow + 2 + (r - 1);
      else if (r === 5 || r === 6) { rowNum = startRow + 2 + (r - 1); isStairRow = true; }
      else rowNum = startRow + 2 + (r + 1);

      seatCols.forEach((colIdx, i) => {
        const seatId = r + seatIds[i];
        if (isStairRow && (seatIds[i] === 'A' || seatIds[i] === 'B')) {
          seats[seatId] = { status: 'stair', name: '🪜 บันไดกลาง / ทางเดิน' };
        } else {
          const range = sheet.getRange(rowNum, colIdx);
          const bg    = range.getBackground().toLowerCase();
          const value = range.getDisplayValue().trim();
          let status = 'vacant';
          if (bg === '#3b82f6' || bg === '#4285f4' || bg === '#cfe2f3' || bg === '#0000ff') status = 'confirmed';
          else if (bg === '#22c55e' || bg === '#34a853' || bg === '#b7e1cd' || bg === '#00ff00') status = 'prebooked';
          else if (bg === '#f59e0b' || bg === '#ff9900') status = 'locked';
          
          seats[seatId] = { 
            status: status, 
            name: (status !== 'vacant') ? value : '',
            metadata: logDataMap[seatId.toUpperCase()] || null 
          };
        }
      });
    }

    return {
      success: true,
      header: {
        busNo:  busNo,
        driver: driverName,
        phone:  driverPhone,
        time:   timeValue,
        day, month, year, station, slotIndex
      },
      seats: seats
    };


  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function getSlotSummary(day, month, year, station) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName(SHEET_SEAT_PLAN);
    if (!sheet) return { success: false, error: 'ไม่พบ Sheet' };

    const times   = (station === 'phuket') ? PHUKET_TIMES : HATYAI_TIMES;
    const results = [];

    for (let i = 0; i < times.length; i++) {
      const startRow = getDayStartRow(day);
      const startCol = getSlotStartCol(station, i);

      let vacant = 0, prebooked = 0, confirmed = 0;
      for (let r = 1; r <= 9; r++) {
        const rowNum = startRow + OFF_SEATS_START + (r - 1);
        const isStair = (r === 5 || r === 6);
        const cols = isStair ? [startCol + 3, startCol + 4] : [startCol, startCol + 1, startCol + 3, startCol + 4];
        cols.forEach(col => {
          const bg = sheet.getRange(rowNum, col).getBackground().toLowerCase();
          if (bg === '#3b82f6' || bg === '#4285f4' || bg === '#cfe2f3' || bg === '#0000ff') confirmed++;
          else if (bg === '#22c55e' || bg === '#34a853' || bg === '#b7e1cd' || bg === '#00ff00') prebooked++;
          else vacant++;
        });
      }

      const busNo = sheet.getRange(startRow + OFF_BUS_INFO, startCol + 1).getDisplayValue();
      results.push({
        slotIndex: i,
        time:      times[i],
        busNo:     busNo || '-',
        vacant, prebooked, confirmed,
        total:     vacant + prebooked + confirmed
      });
    }

    return { success: true, slots: results, times };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ════════════════════════════════════════════════════════════
//  TICKET SYSTEM — จัดการเลขตั๋วและ Log พิเศษ
// ════════════════════════════════════════════════════════════

function generateTicketId() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(SHEET_CUST);
  let lastNum = 0;
  if (logSheet) {
    const ids = logSheet.getRange("A:A").getValues();
    for (let i = ids.length - 1; i >= 1; i--) {
      const val = ids[i][0].toString();
      if (val.startsWith("online")) {
        const numPart = val.replace("online", "");
        lastNum = parseInt(numPart) || 0;
        break;
      }
    }
  }
  const nextNum = lastNum + 1;
  return "online" + nextNum.toString().padStart(6, '0');
}

/**
 * ดึง URL ของ Web App
 */
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

function getTicketData(ticketId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // บังคับให้อัปเดตข้อมูลล่าสุดก่อนค้นหา
    SpreadsheetApp.flush();
    
    // 1. ค้นหา Sheet (ลองหาจากชื่อก่อน ถ้าไม่เจอหาจาก GID)
    let sheet = ss.getSheetByName("ข้อมูลลูกค้า");
    if (!sheet) {
      const sheets = ss.getSheets();
      for (let s of sheets) {
        if (s.getSheetId().toString() === "1305369588") {
          sheet = s;
          break;
        }
      }
    }

    if (!sheet) return { success: false, error: 'ไม่พบ Sheet ข้อมูลลูกค้า (กรุณาเช็คชื่อชีทหรือ GID)' };

    const data = sheet.getDataRange().getDisplayValues();
    const header = data[0];
    const searchId = ticketId.toString().split(',')[0].trim().toLowerCase();

    // 2. เริ่มวนลูปหาข้อมูลจาก "ล่างขึ้นบน" เพื่อให้ได้ข้อมูลล่าสุดเสมอ
    let targetRow = null;
    for (let i = data.length - 1; i >= 1; i--) {
      const currentId = data[i][0].toString().trim();
      const currentIdLower = currentId.toLowerCase();
      let isMatch = (currentIdLower === searchId);

      // ถ้าค้นหาเป็นตัวเลขอย่างเดียว ให้ลองจับคู่แบบยืดหยุ่น (เผื่อลืมพิมพ์ online00)
      if (!isMatch && /^\d+$/.test(searchId)) {
        const numericPart = currentId.match(/\d+$/);
        if (numericPart && Number(numericPart[0]) === Number(searchId)) isMatch = true;
      }

      if (isMatch) {
        const hasName = data[i][1] && data[i][1].toString().trim() !== "";
        const hasSeat = data[i][9] && data[i][9].toString().trim() !== "";

        // ถ้าเจอแถวที่มีทั้งชื่อและที่นั่ง ให้เอาทันที (เป็นแถวที่สมบูรณ์ที่สุด)
        if (hasName && hasSeat) {
           targetRow = data[i];
           break;
        }
        // ถ้าเจอแถวที่มีชื่อ (แต่อาจจะไม่มีที่นั่ง เช่น ยกเลิกไปแล้ว) ให้เก็บไว้ก่อน
        if (hasName && !targetRow) {
           targetRow = data[i];
        }
        // ถ้ายังไม่มีอะไรเลย ให้เก็บแถวนี้ไว้เป็นตัวสำรองสุดท้าย
        if (!targetRow) targetRow = data[i];
      }
    }

    if (!targetRow) return { success: false, error: 'ไม่พบรหัสตั๋ว: ' + ticketId };

    // 3. เมื่อเจอแล้ว ให้หาเพื่อนร่วมกลุ่ม (ที่มีรหัสตั๋วเดียวกัน)
    const allTickets = [];
    for (let i = 1; i < data.length; i++) {
        const currentId = data[i][0].toString().trim().toLowerCase();
        if (currentId === searchId) {
            allTickets.push(extractTicketRow(data[i]));
        }
    }

    if (allTickets.length > 1) {
        return { success: true, isGroup: true, tickets: allTickets, ticketId: targetRow[0] };
    } else {
        return extractTicketRow(targetRow);
    }

  } catch (e) {
    console.error("Error: " + e.toString());
    return { success: false, error: e.toString() };
  }
}
// ฟังก์ชันช่วยสกัดข้อมูลจากแถว (เพื่อลดความซ้ำซ้อน)
function extractTicketRow(row) {
    let payType = 'cash';
    if (row[14] && row[14].toString().toLowerCase() === 'true') payType = 'qr';
    else if (row[15] && row[15].toString().toLowerCase() === 'true') payType = 'agent';
    else if (row[16] && row[16].toString().toLowerCase() === 'true') payType = 'card';
    else if (row[17] && row[17].toString().toLowerCase() === 'true') payType = 'inspector';

    // พยายามเดาสถานีและรอบรถเพื่ออัปเดตสีผังที่นั่งได้ถูกต้อง
    let station = 'hatyai';
    if (row[5] && row[5].toString().includes('ภูเก็ต')) station = 'phuket';

    let slotIndex = 0;
    const times = (station === 'phuket' ? PHUKET_TIMES : HATYAI_TIMES);
    const seatTime = normalizeTime(row[8] || "");
    for (let j = 0; j < times.length; j++) {
      if (normalizeTime(times[j]) === seatTime) {
        slotIndex = j;
        break;
      }
    }

    // แยกวัน เดือน ปี (เผื่อนำไปใช้ในฟอร์มได้แม่นยำขึ้น)
    let d=1, m=1, y=2024;
    if (row[4]) {
      const parts = row[4].split('/');
      if (parts.length === 3) {
        d = parseInt(parts[0]);
        m = parseInt(parts[1]);
        y = parseInt(parts[2]);
        if (y > 2500) y -= 543; // แปลง พ.ศ. เป็น ค.ศ.
      }
    }

    const seatIdRaw = row[9] ? row[9].toString() : "";
    const seats = seatIdRaw.split(/[\s,]+/).filter(s => s.trim() !== "");

    // Auto-detect old (20-col) vs new (21-col) schema
    const isNewRow = (row[16] === true || row[16] === false ||
                      row[16].toString().toLowerCase() === 'true' ||
                      row[16].toString().toLowerCase() === 'false' ||
                      row[16].toString().trim() === '');

    // ค้นหาสถานะจากคอลัมน์ V (Index 21) หรือคำว่า CANCELLED
    let isCancelled = false;
    if (row.length >= 22 && row[21] && row[21].toString().toUpperCase() === "CANCELLED") isCancelled = true;

    const data = {
      success: true,
      ticketNo:    row[0], 
      name:        isCancelled ? (row[1] + " (ยกเลิกแล้ว)") : row[1], 
      phone:       row[2], 
      issuedDate:  row[3], 
      date:        row[4],
      day: d, month: m, year: y, 
      origin:      row[5], 
      destination: row[6], 
      boarding:    row[7], 
      time:        row[8], 
      seatId:      seatIdRaw || (isCancelled ? "คืนที่นั่งแล้ว" : ""), 
      platform:    row[10],
      busNo:       row[11],
      price:       row[12],
      priceType:   payType, 
      issuedBy:    isNewRow ? (row[18] || '') : (row[16] || ''),
      remark:      isCancelled ? "ตั๋วใบนี้ถูกยกเลิกแล้ว" : "", 
      gender:      isNewRow ? (row[20] || '') : (row[19] || ''),
      status:      isCancelled ? "CANCELLED" : "ACTIVE",
      station:     station,
      slotIndex:   slotIndex
    };

    if (seats.length > 1) {
        // แตกข้อมูลเป็นรายที่นั่งสำหรับกรณีกลุ่ม
        const totalPrice = parseFloat(row[12]) || 0;
        const pricePerSeat = Math.floor(totalPrice / seats.length);
        const ticketList = seats.map(s => ({
            ...data,
            seatId: s,
            price: pricePerSeat
        }));
        return {
            success: true,
            isGroup: true,
            tickets: ticketList,
            ticketNo: row[0]
        };
    }

    return data;
}

/**
 * ยืนยันการจองที่นั่ง — แก้ไขใหม่: ไม่อัปเดตลง Sheet ข้อมูลลูกค้าแล้ว (ใช้สำหรับสถานะบนเว็บและคำนวณยอดเท่านั้น)
 */
function confirmSeatBooking(params) {
  try {
    const ss = getSS();
    // ถ้าส่งมาเป็นกลุ่ม (Array ของ bookings)
    if (params.bookings && Array.isArray(params.bookings)) {
      const results = [];
      const sharedTicketId = generateTicketId(); // สร้างรหัสตั๋วเดียวใช้ร่วมกันทั้งกลุ่ม
      params.bookings.forEach(b => {
        b.ticketId = sharedTicketId; // บังคับใช้ ID เดียวกัน
        const res = _processSingleBooking(ss, b);
        results.push(res);
      });
      return { 
        success: true, 
        message: 'บันทึกการจองกลุ่มเรียบร้อย',
        ticketId: sharedTicketId // คืนรหัสเดียว
      };
    } else {
      // โหมดปกติ (1 รายการ หรือจองแบบเดิม)
      return _processSingleBooking(ss, params);
    }
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ฟังก์ชันภายในสำหรับประมวลผล 1 รายการจอง
function _processSingleBooking(ss, params) {
    const sheet = ss.getSheetByName(SHEET_SEAT_PLAN);
    const { ticketId: existingId, day, month, year, station, slotIndex, seatId, passengerName, phone, destination, boardingPoint, price, paymentType, platform, busNo, remarks, time, issuedBy, gender } = params;

    const startRow = getDayStartRow(day);
    const startCol = getSlotStartCol(station, slotIndex);
    const seatList = seatId ? seatId.toString().split(/[\s,]+/).filter(s => s.trim() !== "") : [];
    
    // [1] อัปเดตผังที่นั่ง (UI บน Sheet)
    if (!passengerName || passengerName.trim() === "") {
      seatList.forEach(s => {
        const pos = _getSeatCellPos(s, startRow, startCol);
        if (pos) {
          sheet.getRange(pos.row, pos.col).clearDataValidations()
               .setValue(s).setBackground(COLOR_VACANT).setFontColor('#94a3b8').setFontWeight('normal');
        }
      });
    } else {
      seatList.forEach(s => {
        const pos = _getSeatCellPos(s, startRow, startCol);
        if (pos) {
          sheet.getRange(pos.row, pos.col).clearDataValidations()
               .setValue(passengerName).setBackground(COLOR_CONFIRM).setFontColor('#ffffff').setFontWeight('bold');
        }
      });
    }
    SpreadsheetApp.flush(); // เร่งการอัปเดตสีผังที่นั่งให้เห็นผลทันที
    
    // [2] อัปเดตฐานข้อมูลลูกค้า
    const custSheet = ss.getSheetByName(SHEET_CUST);
    let targetRow = -1;
    let finalTicketId = existingId;

    if (existingId) {
      const ids = custSheet.getRange("A:A").getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (ids[i][0].toString() === existingId.toString()) {
          targetRow = i + 1;
          break;
        }
      }
    }

    // [ใหม่] หากเป็นรายการใหม่ (ไม่มี existingId) ให้เช็คก่อนว่ามีที่นั่งนี้จองไว้แล้วหรือยังในรอบนี้
    // เพื่อป้องกันการกดเบิ้ล หรือการบันทึกซ้ำซ้อน
    if (targetRow === -1 && passengerName && passengerName.trim() !== "") {
      const data = custSheet.getDataRange().getValues();
      const travelDate = `${day}/${month}/${year}`;
      const originLabel = (station === 'phuket' ? 'ภูเก็ต (Phuket)' : 'หาดใหญ่ (Hatyai)');
      
      // วนลูปเช็คจากล่างขึ้นบน
      for (let i = data.length - 1; i >= 1; i--) {
        const r = data[i];
        const sameTrip = (r[4] === travelDate && r[5] === originLabel && r[8] === (time || ""));
        const sameSeat = (r[9] === seatId);
        const isNotCancelled = (r[21] !== "CANCELLED");

        if (sameTrip && sameSeat && isNotCancelled) {
          targetRow = i + 1;
          finalTicketId = r[0]; // ใช้รหัสตั๋วเดิม
          break;
        }
      }
    }

    if (!passengerName || passengerName.trim() === "") {
        // ถ้าเป็นการคืนที่นั่ง และมี Ticket ID เดิม
        if (existingId && targetRow > 0) {
            const currentRowData = custSheet.getRange(targetRow, 1, 1, 13).getValues()[0];
            const currentSeatId = currentRowData[9].toString(); // Column J
            const currentPrice = parseFloat(currentRowData[12]) || 0; // Column M
            
            const currentSeats = currentSeatId.split(/[\s,]+/).filter(s => s.trim() !== "");
            const seatsToCancel = seatId ? seatId.toString().split(/[\s,]+/).filter(s => s.trim() !== "") : [];
            
            // หาที่นั่งที่เหลืออยู่
            const remainingSeats = currentSeats.filter(s => !seatsToCancel.includes(s));
            
            if (remainingSeats.length > 0) {
                // [กรณีคืนบางส่วน] อัปเดตแถวเดิมด้วยที่นั่งที่เหลือ และลดราคาลงตามสัดส่วน
                const pricePerSeat = currentPrice / currentSeats.length;
                const newPrice = pricePerSeat * remainingSeats.length;
                
                custSheet.getRange(targetRow, 10).setValue(remainingSeats.join(', ')); // Update SeatId
                custSheet.getRange(targetRow, 13).setValue(newPrice); // Update Total Price
                
                // ตรวจสอบคอลัมน์สถานะ (V) ถ้ายังไม่ใช่ EDITED ให้เปลี่ยนเป็น EDITED
                if (custSheet.getLastColumn() >= 22) {
                    custSheet.getRange(targetRow, 22).setValue("EDITED");
                }
            } else {
                // [กรณีคืนทั้งหมด] มาร์คใน Log ว่า CANCELLED
                if (custSheet.getRange(1, 22).getValue() !== "สถานะ") {
                    custSheet.getRange(1, 22).setValue("สถานะ");
                }
                custSheet.getRange(targetRow, 22).setValue("CANCELLED");
            }
        }
        return { success: true, message: 'คืนที่นั่งเรียบร้อย' };
    }

    if (!finalTicketId) finalTicketId = generateTicketId();
    
    const now = new Date();
    const dateStr = Utilities.formatDate(now, "GMT+7", "dd/MM/yyyy");
    const timestampStr = Utilities.formatDate(now, "GMT+7", "dd/MM/yyyy HH:mm:ss");
    const travelDate = `${day}/${month}/${year}`;
    
    // ใช้เวลาที่ส่งมา (จาก Manual Ticket) หรือถ้าไม่มีให้ใช้เวลาจากรอบรถ
    let timeLabel = time || "";
    if (!timeLabel) {
      const rawTimeLabel = (station === 'phuket' ? PHUKET_TIMES : HATYAI_TIMES)[slotIndex];
      timeLabel = normalizeTime(rawTimeLabel);
    }

    const originLabel = (station === 'phuket' ? 'ภูเก็ต (Phuket)' : 'หาดใหญ่ (Hatyai)');
    const normalizedDest = normalizeLocation(destination);

    const isCash  = (paymentType === 'cash');
    const isQR    = (paymentType === 'qr');
    const isAgent = (paymentType === 'agent');
    const isCard  = (paymentType === 'card');
    const isInsp  = (paymentType === 'inspector');

    // ตรวจสอบว่าคอลัมน์ขยายหรือยัง ถ้ายังให้ขยายอัตโนมัติ
    const headerQ = custSheet.getRange(1, 17).getValue();
    if (headerQ !== 'ราคาบัตร') {
      setupNewPaymentColumns();
    }

    // 1:TicketId, 2:Name, 3:Phone, 4:BookingDate, 5:TravelDate, 6:Origin, 7:Dest, 8:Boarding, 9:Time, 10:Seat, 
    // 11:Platform, 12:BusNo, 13:Price, 14:Cash, 15:QR, 16:Agent, 17:Card, 18:Insp, 19:IssuedBy, 20:Timestamp, 21:Status(Gender), 22:BookingStatus, 23:ExpireTime
    let finalStatus = existingId ? "EDITED" : "ACTIVE";
    let expireTimeStr = "";
    
    // หากเป็นการล็อคชั่วคราว
    if (params.isLock) {
      finalStatus = "LOCKED";
      const expireDate = new Date(now.getTime() + (params.lockMinutes || 1) * 60000);
      expireTimeStr = expireDate.toISOString();
    }

    const rowData = [
      finalTicketId, passengerName, phone, dateStr, travelDate, originLabel, normalizedDest, boardingPoint, timeLabel, seatId,
      platform, busNo, price, isCash, isQR, isAgent, isCard, isInsp, issuedBy, timestampStr, (gender || ""), finalStatus, expireTimeStr
    ];

    if (targetRow > 0) {
      // ตรวจสอบและสร้างหัวตารางถ้ายังไม่มี
      if (custSheet.getLastColumn() < 23) {
        custSheet.getRange(1, 22).setValue("สถานะ");
        custSheet.getRange(1, 23).setValue("เวลาหมดอายุ");
      }
      custSheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      const dataA = custSheet.getRange("A:A").getValues();
      targetRow = dataA.length + 1;
      for (let i = 0; i < dataA.length; i++) {
        if (dataA[i][0] === "") { targetRow = i + 1; break; }
      }
      // สร้างหัวตารางถ้ายังไม่มี
      if (custSheet.getLastColumn() < 23) {
        custSheet.getRange(1, 22).setValue("สถานะ");
        custSheet.getRange(1, 23).setValue("เวลาหมดอายุ");
      }
      custSheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    }

    // หากเป็นการล็อค ให้เปลี่ยนสีในผังที่นั่งเป็น สีส้ม (#f59e0b) สำหรับทุกที่นั่งที่เลือก
    if (params.isLock) {
      const startRow = getDayStartRow(day);
      const startCol = getSlotStartCol(station, slotIndex);
      const planSheetObj = custSheet.getParent().getSheetByName(SHEET_SEAT_PLAN);
      
      seatList.forEach(s => {
        const seatPos = _getSeatCellPos(s, startRow, startCol);
        if (seatPos) {
          planSheetObj.getRange(seatPos.row, seatPos.col)
            .setBackground('#f59e0b') // ส้ม
            .setFontColor('#ffffff')
            .setFontWeight('bold')
            .setValue(passengerName || 'ล็อคชั่วคราว');
        }
      });
    }

    SpreadsheetApp.flush(); // สำคัญมาก: บังคับบันทึกลง Sheet ทันทีเพื่อให้หน้าพิมพ์ตั๋วดึงข้อมูลได้ทันที
    return { success: true, ticketId: finalTicketId };
}

/**
 * อัปเดตชื่อผู้ขายย้อนหลังเมื่อจะพิมพ์ตั๋ว
 */
function updateTicketSeller(ticketId, sellerName) {
  try {
    const ss = getSS();
    const sheet = ss.getSheetByName(SHEET_CUST);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0].toString() === ticketId.toString()) {
        sheet.getRange(i + 1, 17).setValue(sellerName); // Column Q = 17
        return { success: true };
      }
    }
    return { success: false, error: 'ไม่พบรหัสตั๋วนี้' };
  } catch (e) { return { success: false, error: e.toString() }; }
}



/**
 * ฟังก์ชันสำหรับตั้งค่าเลขตั๋วรายคนเมื่อกดปุ่ม "พิมพ์ตั๋ว"
 */
function setTicketForPrint(ticketId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const eticketSheet = ss.getSheetByName('KRR E-ticket');
    if (eticketSheet) {
      eticketSheet.getRange("H3").setValue(ticketId);
      SpreadsheetApp.flush();
      return { success: true };
    }
    return { success: false, error: 'ไม่พบ Sheet KRR E-ticket' };
  } catch(e) { return { success: false, error: e.toString() }; }
}

// หา row, col ของที่นั่ง seatId ภายใน slot block
function _getSeatCellPos(seatId, startRow, startCol) {
  const match = seatId.match(/^(\d+)([ABCD])$/);
  if (!match) return null;
  const r    = parseInt(match[1]); // 1-9
  const side = match[2];           // A/B/C/D
  
  // แถวที่นั่ง 1-4: startRow+2 -> startRow+5
  // แถวบันได 5-6: startRow+6 -> startRow+7
  // แถวที่นั่ง 7-9: startRow+8 -> startRow+10
  let row;
  if (r <= 6) row = startRow + 2 + (r - 1);
  else row = startRow + 2 + (r + 1);

  let col;
  if (side === 'A') col = startCol;
  else if (side === 'B') col = startCol + 1;
  else if (side === 'C') col = startCol + 3;
  else if (side === 'D') col = startCol + 4;
  else return null;
  
  return { row, col };
}

// ════════════════════════════════════════════════════════════
//  CONFIG — ราคาเส้นทาง
// ════════════════════════════════════════════════════════════

function getPrices() {
  const ss    = getSS();
  const sheet = ss.getSheetByName(SHEET_CONFIG);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  return data.slice(1).map(row => ({
    origin:       row[0],
    destination:  row[1],
    fullPrice:    row[2],
    cardPrice:    row[3],
    agentPrice:   row[4],
    inspectorPrice: row[5]
  }));
}

function savePriceRoute(index, data) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName(SHEET_CONFIG);
    const values = [[data.origin, data.destination, data.fullPrice,
                     data.cardPrice, data.agentPrice, data.inspectorPrice]];
    if (parseInt(index) >= 0) {
      sheet.getRange(parseInt(index) + 2, 1, 1, 6).setValues(values);
    } else {
      sheet.appendRow(values[0]);
    }
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; }
}

function deletePriceRoute(index) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName(SHEET_CONFIG);
    sheet.deleteRow(parseInt(index) + 2);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

// ════════════════════════════════════════════════════════════
//  MANUAL TICKET — ออกตั๋วฉุกเฉินและเซฟลงฐานข้อมูล
// ════════════════════════════════════════════════════════════

function processManualTicket(data) {
  try {
    const ss = getSS();
    const custSheet = ss.getSheetByName('ข้อมูลลูกค้า');
    let ticketId = generateTicketId();

    // Save to Data source (ข้อมูลลูกค้า)
    const now = new Date();
    const dateStr = Utilities.formatDate(now, "GMT+7", "dd/MM/yyyy");
    const timestampStr = Utilities.formatDate(now, "GMT+7", "dd/MM/yyyy HH:mm:ss");
    
    const dateObj = new Date(data.date);
    const mm = (dateObj.getMonth() + 1).toString().padStart(2, '0');
    const dd = dateObj.getDate().toString().padStart(2, '0');
    const yy = dateObj.getFullYear();
    const formattedTravelDate = `${dd}/${mm}/${yy}`;

    const isCash  = (data.payType === 'cash');
    const isQR    = (data.payType === 'qr');
    const isAgent = (data.payType === 'agent');
    const isCard  = (data.payType === 'card');
    const isInsp  = (data.payType === 'inspector');

    // Smart Normalize for Data Validation
    const normalizedFrom = normalizeLocation(data.from);
    const normalizedTo   = normalizeLocation(data.to);
    const normalizedTime = normalizeTime(data.time);

    // Full 22-column structure (added Card, Inspector)
    const rowData = [
      ticketId, data.name, data.phone, dateStr, formattedTravelDate, normalizedFrom, normalizedTo, data.boarding, normalizedTime, data.seatNo,
      data.platform || '7', data.busNo, data.price, isCash, isQR, isAgent, isCard, isInsp, data.issuer, "ตั๋วแมนนวล", timestampStr, (data.gender || "")
    ];

    // Find first empty row in Column A
    const dataA = custSheet.getRange("A:A").getValues();
    let targetRow = dataA.length + 1;
    for (let i = 0; i < dataA.length; i++) {
      if (dataA[i][0] === "") {
        targetRow = i + 1;
        break;
      }
    }
    custSheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);

    // Format the date specifically for the ticket printing UI (Buddhist year)
    let bYear = yy + 543;
    let travelDateForTicket = `${dd}/${mm}/${bYear}`;

    // Package the same exact data structure that `ticket.html` expects
    const printData = {
        ticketNo: ticketId,
        name: data.name,
        phone: data.phone,
        destination: data.to,
        boarding: data.boarding,
        price: data.price,
        priceType: data.payType,
        date: travelDateForTicket,
        time: data.time,
        seatId: data.seatNo,
        busNo: data.busNo,
        platform: data.platform || '7',
        origin: data.from,
        issuedBy: data.issuer
    };

    return { success: true, printData: printData };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

// ════════════════════════════════════════════════════════════
//  BOOKING HISTORY & STATUS MANAGEMENT
// ════════════════════════════════════════════════════════════

function getBookingHistory(limit = 100) {
  try {
    const ss = getSS();
    const sheet = ss.getSheetByName(SHEET_CUST);
    if (!sheet) return { success: false, error: 'ไม่พบ Sheet ข้อมูลลูกค้า' };
    
    const data = sheet.getDataRange().getDisplayValues();
    if (data.length <= 1) return { success: true, history: [] };

    const header = data[0].map(h => h.toString().trim()); // Trim หัวตารางทั้งหมด
    
    const findIdx = (names) => {
      const lowerNames = names.map(n => n.toLowerCase());
      for (let i = 0; i < header.length; i++) {
        if (lowerNames.includes(header[i].toLowerCase())) return i;
      }
      return -1;
    };

    const idxId     = 0; 
    let idxName   = findIdx(['ชื่อผู้โดยสาร', 'ชื่อ', 'Passenger Name', 'Name']);
    if (idxName === -1) idxName = 1; // Fallback to Col B

    let idxPhone  = findIdx(['เบอร์โทร', 'เบอร์โทรศัพท์', 'เบอร์', 'โทร', 'Phone', 'Tel']);
    if (idxPhone === -1) idxPhone = 2; // Fallback to Col C

    let idxTravel = findIdx(['วันที่เดินทาง', 'วันเดินทาง', 'Travel Date', 'Date']);
    if (idxTravel === -1) idxTravel = 4; // Fallback to Col E

    const idxOrigin = findIdx(['ต้นทาง', 'จาก', 'Origin', 'From']);
    const idxDest   = findIdx(['ปลายทาง', 'ถึง', 'Destination', 'To']);
    
    let idxTime   = findIdx(['เวลา', 'Time']);
    if (idxTime === -1) idxTime = 8; // Fallback to Col I

    const idxSeat   = findIdx(['เลขที่นั่ง', 'ที่นั่ง', 'Seat']);
    const idxPrice  = findIdx(['ราคา', 'Price']);
    
    // ค้นหาช่องคนขาย
    let idxIssuer = findIdx(['คนขาย', 'ผู้ทำรายการ', 'ผู้ขาย', 'Issuer', 'เจ้าหน้าที่', 'Seller']);
    if (idxIssuer === -1 && header.length >= 19) idxIssuer = 18; // Column S

    const findLastIdx = (names) => {
      for (let i = header.length - 1; i >= 0; i--) {
        if (names.includes(header[i])) return i;
      }
      return -1;
    };
    let idxStatus = findLastIdx(['BookingStatus', 'สถานะ']);
    if (idxStatus === -1) idxStatus = 21;
    if (idxIssuer === -1 && header.length >= 19) idxIssuer = 18; // Fallback ไปที่ Column S
    // บังคับหาคอลัมน์สถานะ (ช่องที่ 22 หรือ V)

    const history = data.slice(1)
      .filter(row => row[0] && row[0].toString().trim() !== "") 
      .reverse()
      .slice(0, limit)
      .map(row => {
        // ค้นหาสถานะแบบไล่เช็คทุกช่อง (เผื่อเยื้อง)
        let rawStatus = 'ACTIVE';
        
        // 1. ลองเช็คจาก Index ที่ระบุไว้ก่อน (ถ้าเจอ)
        if (idxStatus !== -1 && row[idxStatus]) {
            const v = row[idxStatus].toString().trim().toUpperCase();
            if (v === 'CANCELLED' || v === 'EDITED' || v === 'ACTIVE') rawStatus = v;
        }
        
        // 2. ถ้ายังไม่เจอ ให้ไล่สแกนทุกช่องในแถวนั้น (วิธีนี้ชัวร์ที่สุด)
        if (rawStatus === 'ACTIVE') {
            for (let cell of row) {
                const v = cell.toString().trim().toUpperCase();
                if (v === 'CANCELLED' || v === 'EDITED') {
                    rawStatus = v;
                    break;
                }
            }
        }

        return {
          ticketId:   row[idxId] || '-',
          name:       row[idxName] || '-',
          phone:      row[idxPhone] || '-',
          travelDate: row[idxTravel] || '-',
          origin:     row[idxOrigin] || '-',
          dest:       row[idxDest] || '-',
          time:       row[idxTime] || '-',
          seatId:     row[idxSeat] || '-',
          price:      row[idxPrice] || '0',
          issuedBy:   (idxIssuer !== -1 ? row[idxIssuer] : '-') || '-',
          status:     rawStatus
        };
      });

    return { success: true, history: history };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function cancelBookingById(ticketId) {
  try {
    const ss = getSS();
    const custSheet = ss.getSheetByName(SHEET_CUST);
    const planSheet = ss.getSheetByName(SHEET_SEAT_PLAN);
    
    const ids = custSheet.getRange("A:A").getValues();
    let targetRow = -1;
    for (let i = ids.length - 1; i >= 1; i--) {
      if (ids[i][0].toString() === ticketId.toString()) {
        targetRow = i + 1;
        break;
      }
    }

    if (targetRow === -1) return { success: false, error: 'ไม่พบรหัสตั๋ว: ' + ticketId };

    // 1. Mark as CANCELLED in Cust Log
    custSheet.getRange(targetRow, 22).setValue("CANCELLED"); // Column V = 22

    // 2. Clear from Seat Plan
    const rowData = custSheet.getRange(targetRow, 1, 1, 10).getDisplayValues()[0];
    const travelDate = rowData[4]; // E: TravelDate (dd/mm/yyyy)
    const stationRaw = rowData[5]; // F: Origin
    const timeLabel  = rowData[8]; // I: Time
    const seatIdRaw  = rowData[9]; // J: Seat

    if (travelDate && seatIdRaw) {
      const dateParts = travelDate.split('/');
      const day = parseInt(dateParts[0]);
      const station = stationRaw.includes('ภูเก็ต') ? 'phuket' : 'hatyai';
      
      // Find Slot Index
      let slotIdx = 0;
      const times = (station === 'phuket' ? PHUKET_TIMES : HATYAI_TIMES);
      for (let j = 0; j < times.length; j++) {
        if (normalizeTime(times[j]) === normalizeTime(timeLabel)) {
          slotIdx = j;
          break;
        }
      }

      const startRow = getDayStartRow(day);
      const startCol = getSlotStartCol(station, slotIdx);
      const seatList = seatIdRaw.split(/[\s,]+/).filter(s => s.trim() !== "");

      seatList.forEach(s => {
        const pos = _getSeatCellPos(s, startRow, startCol);
        if (pos) {
          planSheet.getRange(pos.row, pos.col)
                   .clearDataValidations()
                   .setValue(s)
                   .setBackground(COLOR_VACANT)
                   .setFontColor('#94a3b8')
                   .setFontWeight('normal');
        }
      });
    }

    SpreadsheetApp.flush();
    return { success: true, message: 'ยกเลิกการจองและคืนที่นั่งเรียบร้อยแล้ว' };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ════════════════════════════════════════════════════════════
//  HELPER FUNCTIONS
// ════════════════════════════════════════════════════════════

function getTrips() {
  try {
    const sheet = getSS().getSheetByName(SHEET_TRIPS);
    if (!sheet) return [];
    const rows    = sheet.getDataRange().getValues();
    const headers = rows[0];
    return rows.slice(1).reverse().map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
  } catch (e) { return []; }
}

function getTicketLog(limit) {
  try {
    const sheet = getSS().getSheetByName(SHEET_LOG);
    if (!sheet) return [];
    const rows    = sheet.getDataRange().getValues();
    const headers = rows[0];
    const data    = rows.slice(1).reverse();
    const result  = limit ? data.slice(0, limit) : data;
    return result.map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
  } catch (e) { return []; }
}

// ════════════════════════════════════════════════════════════
//  UTILS
// ════════════════════════════════════════════════════════════

function storePreviewData(data) {
  CacheService.getUserCache().put('trip_preview', JSON.stringify(data), 600);
  return true;
}

function getPreviewData() {
  const d = CacheService.getUserCache().get('trip_preview');
  return d ? JSON.parse(d) : null;
}

function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

function getConfig() {
  return {
    hatyaiTimes: HATYAI_TIMES,
    phuketTimes: PHUKET_TIMES
  };
}

/**
 * Smart Time Mapping เพื่อให้ผ่านกฎ Data Validation
 * เช่น 09:00 -> 9:00 (เวลาต้นทาง)
 */
function normalizeTime(time) {
  if (!time) return "";
  let t = time.toString().trim();
  // ตัด 0 นำหน้า (เช่น 09:00 -> 9:00)
  t = t.replace(/^0/, '');
  // เติมสร้อยถ้ายังไม่มี
  if (t && !t.includes("(เวลาต้นทาง)")) {
    t += " (เวลาต้นทาง)";
  }
  return t;
}

/**
 * Smart Mapping เพื่อให้ผ่านกฎ Data Validation ใน Sheet ข้อมูลลูกค้า
 * โดยจะเติมภาษาอังกฤษในวงเล็บให้หัวเมืองใหญ่โดยอัตโนมัติ
 */
function normalizeLocation(loc) {
  if (!loc) return "";
  const s = loc.trim();
  const map = {
    "หาดใหญ่": "หาดใหญ่ (Hatyai)",
    "ภูเก็ต": "ภูเก็ต (Phuket)",
    "ตรัง": "ตรัง (Trang)",
    "กระบี่": "กระบี่ (Krabi)",
    "พังงา": "พังงา (Phangnga)",
    "โคกกลอย": "โคกกลอย (Khok-Kloi)"
  };
  // ถ้ามีวงเล็บอยู่แล้วไม่ต้องทำอะไร
  if (s.includes("(")) return s;
  return map[s] || s;
}

/**
 * เรียกใช้ครั้งเดียว: เพิ่มคอลัมน์ ราคาบัตร และ นายตรวจ ที่ชีท ข้อมูลลูกค้า
 */
function setupNewPaymentColumns() {
  try {
    const ss = getSS();
    const sheet = ss.getSheetByName('ข้อมูลลูกค้า');
    if (!sheet) {
      Logger.log('ไม่พบ Sheet ข้อมูลลูกค้า');
      return;
    }

    const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col17Val = headerRow[16] ? headerRow[16].toString() : '';
    
    if (col17Val !== 'ราคาบัตร') {
      sheet.insertColumnsAfter(16, 2);
      sheet.getRange(1, 17).setValue('ราคาบัตร');
      sheet.getRange(1, 18).setValue('นายตรวจ');
    }

    SpreadsheetApp.flush();
  } catch(e) {
    Logger.log('เกิดข้อผิดพลาด: ' + e.toString());
  }
}

function getAdminPin() { return ADMIN_PIN; }
