function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Hospital Finance Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function checkAdminStatus() {
  const userEmail = Session.getActiveUser().getEmail();
  const effectiveUser = Session.getEffectiveUser().getEmail();
  
  // รายชื่อผู้ดูแลระบบ
  const adminEmails = [
    effectiveUser,
    "admin@example.com",
    "khemloveice@gmail.com"
  ];
  
  // ตรวจสอบว่าเป็น Admin หรือไม่
  // 1. ต้องมี Email (ไม่เป็นค่าว่าง)
  // 2. อยู่ในรายชื่อ adminEmails หรือเป็นเจ้าของสคริปต์
  let isAdmin = false;
  if (userEmail !== "") {
    isAdmin = adminEmails.includes(userEmail.toLowerCase()) || userEmail === effectiveUser;
  }
  
  return { 
    isAdmin: isAdmin,
    user: userEmail || "Anonymous (กรุณาเปลี่ยนการ Deploy เป็น 'User accessing the web app')"
  };
}

// SETUP SHEETS
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const requiredSheets = [
    { name: "RAW_IPD", headers: ["AN", "Ward_Name", "ward_id", "useDrg", "DischargeDate", "ยอดcomplete", "ยอดเงิน", "จำนวนชดเชย", "ชำระเงินเอง", "ADJRW"] },
    { name: "CONFIG_WARD", headers: ["ward_id", "ward_name", "group_name"] },
    { name: "CONFIG_RIGHT", headers: ["useDrg", "right_group", "right_name"] },
    { name: "CONFIG_ICD", headers: ["ICD_Code", "ICD_Name", "ICD_Group"] }, 
    { name: "RAW_OPD", headers: ["HN", "Clinic_Name", "Clinic_ID", "VisitDate", "ยอดcomplete", "ยอดเงิน", "จำนวนชดเชย", "ชำระเงินเอง"] },
    { name: "SUMMARY_MAIN", headers: ["Fiscal_Year", "Month", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"] },
    { name: "SUMMARY_WARD", headers: ["Fiscal_Year", "Month", "Group_Name", "Ward_Name", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"] },
    { name: "SUMMARY_RIGHT", headers: ["Fiscal_Year", "Month", "Ward_Name", "useDrg", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"] },
    { name: "SUMMARY_ADJRW", headers: ["Fiscal_Year", "Month", "Ward_Name", "ADJRW"] },
    { name: "SUMMARY_ICD", headers: ["Fiscal_Year", "Month", "YearMonth", "PrimaryICD", "ICD_NAME", "ICD_GROUP", "Cases", "Expense", "Compensation", "ProfitLoss", "SUM_ADJRW", "AVG_ADJRW", "CompensationPercent", "All_ICD_Codes"] },
    { name: "SUMMARY_OPD_MAIN", headers: ["Fiscal_Year", "Month", "Clinic_Name", "Cases", "Expense", "Revenue", "Compensation", "SelfPay"] },
    { name: "SUMMARY_OPD_CLINIC", headers: ["Fiscal_Year", "Month", "Clinic_Name", "Cases", "Expense", "Revenue", "Compensation", "SelfPay"] },
    { name: "LOG_IMPORT", headers: ["Timestamp", "User", "Action", "Status", "Message", "Rows Added", "Rows Skipped"] }
  ];

  requiredSheets.forEach(sheetDef => {
    let sheet = ss.getSheetByName(sheetDef.name);
    if (!sheet) {
      sheet = ss.insertSheet(sheetDef.name);
      sheet.appendRow(sheetDef.headers);
      sheet.getRange(1, 1, 1, sheetDef.headers.length).setFontWeight("bold").setBackground("#d9ead3");
    }
  });
  return "ตรวจสอบและสร้างชีตเรียบร้อยแล้ว (อัปเดตโครงสร้าง ICD)";
}

// DATA PROCESSING (Admin)
// --- ประมวลผลข้อมูล IPD ---
function processIPDSummary() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    setupSheets();
    
    const rawSheet = ss.getSheetByName("RAW_IPD");
    const rawData = rawSheet.getDataRange().getValues();
    if (rawData.length <= 1) return { success: false, message: "ไม่พบข้อมูลในชีต RAW_IPD" };
    const headers = rawData.shift();

    const wardConfigSheet = ss.getSheetByName("CONFIG_WARD");
    let wardConfig = {};
    if (wardConfigSheet && wardConfigSheet.getLastRow() > 1) {
      const wc = wardConfigSheet.getRange(2, 1, wardConfigSheet.getLastRow() - 1, 3).getValues();
      wc.forEach(row => { wardConfig[String(row[0]).trim()] = { ward: row[1], group: row[2] }; });
    }

    const icdConfigSheet = ss.getSheetByName("CONFIG_ICD");
    let icdMap = {};
    if (icdConfigSheet && icdConfigSheet.getLastRow() > 1) {
      const ic = icdConfigSheet.getRange(2, 1, icdConfigSheet.getLastRow() - 1, 3).getValues();
      ic.forEach(r => { icdMap[String(r[0]).trim()] = { name: r[1], group: r[2] }; });
    }

    const idx = {
      AN: headers.indexOf("AN"),
      ward_id: headers.indexOf("ward_id"),
      useDrg: headers.indexOf("useDrg"),
      expense: headers.indexOf("ยอดcomplete"),
      revenue: headers.indexOf("ยอดเงิน"),
      compensation: headers.indexOf("จำนวนชดเชย"),
      selfPay: headers.indexOf("ชำระเงินเอง"),
      adjrw: headers.indexOf("ADJRW"),
      icdCode: headers.indexOf("ICDCode"),
      date: headers.findIndex(h => h && String(h).toLowerCase().replace(/\s/g, "") === "dischargedate")
    };

    let wardSummary = {};
    let rightSummary = {};
    let mainSummary = {}; 
    let adjrwSummary = {}; 
    let icdSummary = {}; 
    let monthCounts = {}; 
    let totalRawRecords = 0;
    const thaiMonths = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];

    rawData.forEach(row => {
      let dateVal = row[idx.date];
      if (!dateVal || isNaN(new Date(dateVal))) return;
      let d = new Date(dateVal);
      let month = d.getMonth() + 1;
      let year = d.getFullYear() + (d.getFullYear() < 2500 ? 543 : 0);
      let fYear = month >= 10 ? year + 1 : year;
      let mName = thaiMonths[d.getMonth()];
      let timeKey = fYear + "_" + mName;
      let monthKey = fYear + "_" + month;
      
      let wId = String(row[idx.ward_id]).trim();
      let wardName = wardConfig[wId] ? wardConfig[wId].ward : wId;
      let groupName = wardConfig[wId] ? wardConfig[wId].group : "ไม่ระบุกลุ่ม";
      let useDrg = String(row[idx.useDrg]).trim();
      
      let exp = Number(row[idx.expense]) || 0;
      let rev = Number(row[idx.revenue]) || 0;
      let comp = Number(row[idx.compensation]) || 0;
      let self = Number(row[idx.selfPay]) || 0;
      let adjrw = Number(row[idx.adjrw]) || 0;

      // Logic สำหรับ ICD (Primary ICD)
      let fullIcd = String(row[idx.icdCode] || "").trim();
      let primaryIcd = fullIcd.split(',')[0].trim();

      let wKey = timeKey + "_" + wardName;
      if (!wardSummary[wKey]) wardSummary[wKey] = { year: fYear, month: mName, group: groupName, ward: wardName, cases: 0, expense: 0, revenue: 0, comp: 0, selfPay: 0, adjrw: 0 };
      wardSummary[wKey].cases += 1; wardSummary[wKey].expense += exp; wardSummary[wKey].revenue += rev; wardSummary[wKey].comp += comp; wardSummary[wKey].selfPay += self; wardSummary[wKey].adjrw += adjrw;

      let rKey = timeKey + "_" + wardName + "_" + useDrg;
      if (!rightSummary[rKey]) rightSummary[rKey] = { year: fYear, month: mName, ward: wardName, useDrg: useDrg, cases: 0, expense: 0, revenue: 0, comp: 0, selfPay: 0, adjrw: 0 };
      rightSummary[rKey].cases += 1; rightSummary[rKey].expense += exp; rightSummary[rKey].revenue += rev; rightSummary[rKey].comp += comp; rightSummary[rKey].selfPay += self; rightSummary[rKey].adjrw += adjrw;

      if (!mainSummary[monthKey]) mainSummary[monthKey] = { fYear: fYear, mName: mName, cases: 0, exp: 0, rev: 0, comp: 0, self: 0, adjrw: 0 };
      mainSummary[monthKey].cases++; mainSummary[monthKey].exp += exp; mainSummary[monthKey].rev += rev; mainSummary[monthKey].comp += comp; mainSummary[monthKey].self += self; mainSummary[monthKey].adjrw += adjrw;

      let adjKey = monthKey + "_" + wardName;
      if (!adjrwSummary[adjKey]) adjrwSummary[adjKey] = { fYear: fYear, mName: mName, wardName: wardName, adjrw: 0 };
      adjrwSummary[adjKey].adjrw += adjrw;

      // สรุปข้อมูลราย ICD
      if (primaryIcd) {
        let icdKey = monthKey + "_" + primaryIcd;
        if (!icdSummary[icdKey]) {
          let iInfo = icdMap[primaryIcd] || { name: "ไม่พบข้อมูลรหัสโรค", group: "ไม่ระบุกลุ่ม" };
          icdSummary[icdKey] = { fYear, mName, monthKey, code: primaryIcd, name: iInfo.name, group: iInfo.group, cases: 0, exp: 0, comp: 0, adjrw: 0, allCodes: "" };
        }
        icdSummary[icdKey].cases++;
        icdSummary[icdKey].exp += exp;
        icdSummary[icdKey].comp += comp;
        icdSummary[icdKey].adjrw += adjrw;
        icdSummary[icdKey].allCodes = fullIcd; // เก็บ All ICD ไว้ดูประกอบ
      }

      monthCounts[mName] = (monthCounts[mName] || 0) + 1;
      totalRawRecords++;
    });

    const sheetWard = ss.getSheetByName("SUMMARY_WARD"); sheetWard.clearContents();
    let wardOutput = [["Fiscal_Year", "Month", "Group_Name", "Ward_Name", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"]];
    for (let k in wardSummary) { let ws = wardSummary[k]; wardOutput.push([ws.year, ws.month, ws.group, ws.ward, ws.cases, ws.expense, ws.revenue, ws.comp, ws.selfPay, ws.adjrw]); }
    if (wardOutput.length > 1) sheetWard.getRange(1, 1, wardOutput.length, 10).setValues(wardOutput);

    const sheetRight = ss.getSheetByName("SUMMARY_RIGHT"); sheetRight.clearContents();
    let rightOutput = [["Fiscal_Year", "Month", "Ward_Name", "useDrg", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"]];
    for (let k in rightSummary) { let rs = rightSummary[k]; rightOutput.push([rs.year, rs.month, rs.ward, rs.useDrg, rs.cases, rs.expense, rs.revenue, rs.comp, rs.selfPay, rs.adjrw]); }
    if (rightOutput.length > 1) sheetRight.getRange(1, 1, rightOutput.length, 10).setValues(rightOutput);

    const mainSheet = ss.getSheetByName("SUMMARY_MAIN");
    if (mainSheet) {
      mainSheet.clearContents().appendRow(["Fiscal_Year", "Month", "Cases", "Expense", "Revenue", "Compensation", "SelfPay", "ADJRW"]);
      const mainOutput = Object.values(mainSummary).map(m => [m.fYear, m.mName, m.cases, m.exp, m.rev, m.comp, m.self, m.adjrw]);
      if (mainOutput.length > 0) mainSheet.getRange(2, 1, mainOutput.length, 8).setValues(mainOutput);
    }

    const adjrwSheet = ss.getSheetByName("SUMMARY_ADJRW");
    if (adjrwSheet) {
      adjrwSheet.clearContents().appendRow(["Fiscal_Year", "Month", "Ward_Name", "ADJRW"]);
      const adjOutput = Object.values(adjrwSummary).map(a => [a.fYear, a.mName, a.wardName, a.adjrw]);
      if (adjOutput.length > 0) adjrwSheet.getRange(2, 1, adjOutput.length, 4).setValues(adjOutput);
    }

    // บันทึกลง SUMMARY_ICD
    const icdSheet = ss.getSheetByName("SUMMARY_ICD");
    if (icdSheet) {
      icdSheet.clearContents().appendRow(["Fiscal_Year", "Month", "YearMonth", "PrimaryICD", "ICD_NAME", "ICD_GROUP", "Cases", "Expense", "Compensation", "ProfitLoss", "SUM_ADJRW", "AVG_ADJRW", "CompensationPercent", "All_ICD_Codes"]);
      const icdOutput = Object.values(icdSummary).map(i => {
        let pLoss = i.comp - i.exp;
        let cPct = i.exp > 0 ? (i.comp / i.exp) * 100 : 0;
        let avgAdj = i.cases > 0 ? i.adjrw / i.cases : 0;
        return [i.fYear, i.mName, i.monthKey, i.code, i.name, i.group, i.cases, i.exp, i.comp, pLoss, i.adjrw, avgAdj, cPct, i.allCodes];
      });
      if (icdOutput.length > 0) icdSheet.getRange(2, 1, icdOutput.length, 14).setValues(icdOutput);
    }

    const now = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm");
    PropertiesService.getScriptProperties().setProperty('LAST_PROCESS_TIME', now);
    
    const logMsg = "สรุป: " + Object.keys(monthCounts).map(m => m + ": " + monthCounts[m] + " แถว").join(", ");
    writeLog("Process Summary IPD", "SUCCESS", logMsg, totalRawRecords, 0);

    return { success: true, message: "ประมวลผลข้อมูล IPD สำเร็จ (รวมข้อมูล ICD เรียบร้อยแล้ว)" };
  } catch (e) {
    writeLog("Process Summary IPD", "FAILED", e.toString(), 0, 0);
    return { success: false, message: "เกิดข้อผิดพลาดในการประมวลผล: " + e.toString() };
  }
}

// ====== VIEW: ICD ======
function getIPDICDDashboard(filters) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const fYear = filters ? String(filters.year) : "";
    const fMonth = filters ? filters.month : "";

    const monthOrder = ["ตุลาคม", "พฤศจิกายน", "ธันวาคม", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน"];
    let years = new Set();
    let monthsSet = new Set();
    let trendData = { labels: monthOrder, revenue: new Array(12).fill(0), compensation: new Array(12).fill(0) };
    let kpi = { cases: 0, expense: 0, revenue: 0, compensation: 0, selfPay: 0, gap: 0, sumAdjrw: 0, avgAdjrw: 0 };

    // 1. KPI & Trend จาก SUMMARY_MAIN
    const mainSheet = ss.getSheetByName("SUMMARY_MAIN");
    if (mainSheet) {
      const mainRaw = mainSheet.getDataRange().getValues();
      const mh = mainRaw.length > 0 ? mainRaw.shift() : [];
      const idxY = mh.indexOf("Fiscal_Year"), idxM = mh.indexOf("Month"), idxR = mh.indexOf("Revenue"), idxC = mh.indexOf("Compensation"), idxCs = mh.indexOf("Cases"), idxE = mh.indexOf("Expense"), idxS = mh.indexOf("SelfPay"), idxA = mh.indexOf("ADJRW");
      
      if (idxY !== -1 && idxM !== -1) {
        mainRaw.forEach(row => {
          let y = String(row[idxY]), m = String(row[idxM]);
          years.add(y);
          if (fYear === "" || fYear === y) {
            monthsSet.add(m);
            let mIdx = monthOrder.indexOf(m);
            if (mIdx !== -1) {
              trendData.revenue[mIdx] += Number(row[idxR]) || 0;
              trendData.compensation[mIdx] += Number(row[idxC]) || 0;
            }
          }
          if ((fYear === "" || fYear === y) && (fMonth === "" || fMonth === m)) {
            kpi.cases += Number(row[idxCs]) || 0; kpi.expense += Number(row[idxE]) || 0; kpi.revenue += Number(row[idxR]) || 0;
            kpi.compensation += Number(row[idxC]) || 0; kpi.selfPay += Number(row[idxS]) || 0; kpi.sumAdjrw += Number(row[idxA]) || 0;
          }
        });
      }
    }
    kpi.gap = kpi.expense - kpi.compensation;
    kpi.avgAdjrw = kpi.cases > 0 ? kpi.sumAdjrw / kpi.cases : 0;

    // 2. ข้อมูล ICD
    const icdSheet = ss.getSheetByName("SUMMARY_ICD");
    let icdAgg = {};
    if (icdSheet) {
      const icdRaw = icdSheet.getDataRange().getValues();
      const ih = icdRaw.length > 0 ? icdRaw.shift() : [];
      const idxY = ih.indexOf("Fiscal_Year"), idxM = ih.indexOf("Month"), idxCode = ih.indexOf("PrimaryICD"), idxName = ih.indexOf("ICD_NAME"), idxGrp = ih.indexOf("ICD_GROUP"), idxCs = ih.indexOf("Cases"), idxE = ih.indexOf("Expense"), idxC = ih.indexOf("Compensation"), idxA = ih.indexOf("SUM_ADJRW"), idxP = ih.indexOf("ProfitLoss");
      
      if (idxY !== -1 && idxCode !== -1) {
        icdRaw.forEach(row => {
          if ((fYear === "" || fYear === String(row[idxY])) && (fMonth === "" || fMonth === String(row[idxM]))) {
            let code = row[idxCode];
            if (!icdAgg[code]) icdAgg[code] = { code, name: row[idxName], group: row[idxGrp], cases: 0, exp: 0, comp: 0, adjrw: 0, profit: 0 };
            icdAgg[code].cases += Number(row[idxCs]) || 0; icdAgg[code].exp += Number(row[idxE]) || 0; icdAgg[code].comp += Number(row[idxC]) || 0; icdAgg[code].adjrw += Number(row[idxA]) || 0; icdAgg[code].profit += Number(row[idxP]) || 0;
          }
        });
      }
    }

    let icdList = Object.values(icdAgg).sort((a,b) => b.cases - a.cases);
    // จำกัดให้แสดงในตารางแค่ Top 300 ป้องกันเบราว์เซอร์ค้าง
    let rows = icdList.slice(0, 300).map((i, idx) => [idx + 1, i.code, i.name, i.cases, i.exp, i.comp, i.profit, calcPct(i.comp, i.exp), i.cases > 0 ? i.adjrw/i.cases : 0]);
    
    const colorDanger = 'rgba(220, 53, 69, 0.8)', colorPrimary = 'rgba(13, 110, 253, 0.8)', colorSuccess = 'rgba(25, 135, 84, 0.8)', colorDark = 'rgba(33, 37, 41, 0.8)';
    let lastUpdate = "-";
    const logSheet = ss.getSheetByName("LOG_IMPORT");
    if (logSheet && logSheet.getLastRow() > 1) {
      const tsValue = logSheet.getRange(logSheet.getLastRow(), 1).getValue();
      if (tsValue) lastUpdate = (tsValue instanceof Date) ? Utilities.formatDate(tsValue, "GMT+7", "dd/MM/yyyy HH:mm") : String(tsValue);
    }

    return { 
      kpi, trendChart: trendData, table: { headers: ["ลำดับ", "รหัสโรค", "ชื่อโรค", "เคส", "ค่าใช้จ่าย", "เงินชดเชย", "กำไร/ขาดทุน", "%ชดเชย", "ADJRW เฉลี่ย"], types: ["str", "str", "str", "num", "cur", "cur", "cur", "pct", "num2"], rows },
      chart1: { title: 'Top 10 โรคตามจำนวนเคส', icon: 'fa-users', type: 'bar', labels: icdList.slice(0, 10).map(i => i.code), datasets: [{ label: 'จำนวนเคส', data: icdList.slice(0, 10).map(i => i.cases), backgroundColor: colorPrimary }] },
      chart2: { title: 'Top 10 โรคตามค่าใช้จ่ายรวม', icon: 'fa-money-bill-wave', type: 'bar', labels: [...icdList].sort((a,b) => b.exp - a.exp).slice(0, 10).map(i => i.code), datasets: [{ label: 'ค่าใช้จ่าย', data: [...icdList].sort((a,b) => b.exp - a.exp).slice(0, 10).map(i => i.exp), backgroundColor: colorDanger }] },
      chart3: { title: 'Top 10 โรคที่ทำกำไรสูงสุด', icon: 'fa-chart-line', type: 'bar', labels: [...icdList].sort((a,b) => b.profit - a.profit).slice(0, 10).map(i => i.code), datasets: [{ label: 'กำไร', data: [...icdList].sort((a,b) => b.profit - a.profit).slice(0, 10).map(i => i.profit), backgroundColor: colorSuccess }] },
      chart4: { title: 'Top 10 โรคตาม ADJRW รวม', icon: 'fa-weight', type: 'bar', labels: [...icdList].sort((a,b) => b.adjrw - a.adjrw).slice(0, 10).map(i => i.code), datasets: [{ label: 'ADJRW รวม', data: [...icdList].sort((a,b) => b.adjrw - a.adjrw).slice(0, 10).map(i => i.adjrw), backgroundColor: colorDark }] },
      filterOptions: { years: Array.from(years).sort().reverse(), months: monthOrder.filter(m => monthsSet.has(m)) }, lastUpdate 
    };
  } catch (e) {
    return { kpi: { cases: 0, expense: 0, revenue: 0, compensation: 0, selfPay: 0, gap: 0, sumAdjrw: 0, avgAdjrw: 0 }, trendChart: { labels: [], revenue: [], compensation: [] }, chart1: null, chart2: null, chart3: null, chart4: null, table: { headers: [], rows: [], types: [] }, filterOptions: { years: [], months: [] }, lastUpdate: "Error: " + e.toString() };
  }
}

// --- [SKELETON] ประมวลผลข้อมูล OPD ---
function processOPDSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const opdRawSheet = ss.getSheetByName("RAW_OPD");
  const opdData = opdRawSheet.getDataRange().getValues();
  
  if (opdData.length <= 1) {
    writeLog("Process Summary OPD", "FAILED", "ไม่พบข้อมูลในชีต RAW_OPD", 0, 0);
    return { success: false, message: "ไม่พบข้อมูลในชีต RAW_OPD" };
  }
  
  // TODO: เพิ่ม Logic การสรุปข้อมูล OPD ลง SUMMARY_OPD_MAIN / SUMMARY_OPD_CLINIC
  
  const now = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm");
  writeLog("Process Summary OPD", "SUCCESS", "ขึ้นโครงสร้าง OPD สำเร็จ", 0, 0);
  return { success: true, message: "ประมวลผลข้อมูล OPD (Skeleton) สำเร็จ" };
}

// ฟังก์ชันบันทึก LOG (รูปแบบเดิม 7 คอลัมน์)
function writeLog(action, status, message, rowsAdded, rowsSkipped) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("LOG_IMPORT");
    if (sheet) {
      sheet.appendRow([
        new Date().toLocaleString('th-TH'), // Timestamp
        Session.getActiveUser().getEmail() || "Unknown", // User
        action, // Action
        status || "SUCCESS", // Status
        message || "", // Message
        rowsAdded || 0, // Rows Added
        rowsSkipped || 0 // Rows Skipped
      ]);
    }
  } catch (e) {
    console.error("Log error: " + e.message);
  }
}

// helper to calculate %
function calcPct(comp, exp) {
  if (!exp || exp === 0) return "0.00%";
  return ((comp / exp) * 100).toFixed(2) + "%";
}

// DASHBOARD BASE DATA FETCHER
function getDashboardBaseData(filters) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fYear = filters ? String(filters.year) : "";
  const fMonth = filters ? filters.month : "";

  const rightConfigSheet = ss.getSheetByName("CONFIG_RIGHT");
  let rightConfig = {};
  if (rightConfigSheet && rightConfigSheet.getLastRow() > 1) {
    rightConfigSheet.getRange(2,1,rightConfigSheet.getLastRow()-1,3).getValues().forEach(r => {
      rightConfig[String(r[0]).trim()] = { right_group: r[1] || "ไม่ระบุกลุ่ม", right_name: r[2] || r[0] };
    });
  }

  const wardSheet = ss.getSheetByName("SUMMARY_WARD");
  const wardRaw = wardSheet ? wardSheet.getDataRange().getValues() : [];
  const wh = wardRaw.length > 0 ? wardRaw.shift() : [];
  
  const rightSheet = ss.getSheetByName("SUMMARY_RIGHT");
  const rightRaw = rightSheet ? rightSheet.getDataRange().getValues() : [];
  const rh = rightRaw.length > 0 ? rightRaw.shift() : [];

  let wardsFiltered = [];
  let rightsFiltered = [];
  let kpi = { cases: 0, expense: 0, revenue: 0, compensation: 0, selfPay: 0, gap: 0, sumAdjrw: 0, avgAdjrw: 0 };
  let years = new Set();
  let months = new Set();
  
  const monthOrder = ["ตุลาคม", "พฤศจิกายน", "ธันวาคม", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน"];
  let trendData = { labels: monthOrder, revenue: new Array(12).fill(0), compensation: new Array(12).fill(0) };

  wardRaw.forEach(row => {
    let y = String(row[wh.indexOf("Fiscal_Year")]);
    let m = String(row[wh.indexOf("Month")]);
    years.add(y);
    if (fYear === "" || fYear === y) months.add(m);

    if (fYear === "" || fYear === y) {
      let mIdx = monthOrder.indexOf(m);
      if (mIdx !== -1) {
        trendData.revenue[mIdx] += Number(row[wh.indexOf("Revenue")]) || 0;
        trendData.compensation[mIdx] += Number(row[wh.indexOf("Compensation")]) || 0;
      }
    }

    if ((fYear === "" || fYear === y) && (fMonth === "" || fMonth === m)) {
      let cases = Number(row[wh.indexOf("Cases")]) || 0;
      let exp = Number(row[wh.indexOf("Expense")]) || 0;
      let comp = Number(row[wh.indexOf("Compensation")]) || 0;
      let self = Number(row[wh.indexOf("SelfPay")]) || 0;
      let rev = comp + self; // รายรับรวม = เงินชดเชย + คนไข้จ่ายเอง
      let adjrw = Number(row[wh.indexOf("ADJRW")]) || 0;

      wardsFiltered.push({
        group: row[wh.indexOf("Group_Name")],
        ward: row[wh.indexOf("Ward_Name")],
        cases, expense: exp, revenue: rev, compensation: comp, selfPay: self, adjrw
      });
      
      kpi.cases += cases; kpi.expense += exp; kpi.revenue += rev; kpi.compensation += comp; kpi.selfPay += self; kpi.sumAdjrw += adjrw;
    }
  });

  kpi.gap = kpi.expense - kpi.compensation;
  kpi.avgAdjrw = kpi.cases > 0 ? kpi.sumAdjrw / kpi.cases : 0;

  rightRaw.forEach(row => {
    let y = String(row[rh.indexOf("Fiscal_Year")]);
    let m = String(row[rh.indexOf("Month")]);
    if ((fYear === "" || fYear === y) && (fMonth === "" || fMonth === m)) {
      let useDrg = String(row[rh.indexOf("useDrg")]).trim();
      let rg = rightConfig[useDrg] ? rightConfig[useDrg].right_group : (useDrg || "ไม่ระบุกลุ่ม");
      let cases = Number(row[rh.indexOf("Cases")]) || 0;
      let exp = Number(row[rh.indexOf("Expense")]) || 0;
      let rev = Number(row[rh.indexOf("Revenue")]) || 0;
      let comp = Number(row[rh.indexOf("Compensation")]) || 0;
      let self = Number(row[rh.indexOf("SelfPay")]) || 0;
      let adjrw = Number(row[rh.indexOf("ADJRW")]) || 0;

      rightsFiltered.push({
        ward: row[rh.indexOf("Ward_Name")],
        useDrg, right_group: rg,
        cases, expense: exp, revenue: rev, compensation: comp, selfPay: self, adjrw
      });
    }
  });

  let lastUpdate = "-";
  const logSheet = ss.getSheetByName("LOG_IMPORT");
  if (logSheet && logSheet.getLastRow() > 1) {
    const tsValue = logSheet.getRange(logSheet.getLastRow(), 1).getValue();
    if (tsValue) {
      lastUpdate = (tsValue instanceof Date) ? Utilities.formatDate(tsValue, "GMT+7", "dd/MM/yyyy HH:mm") : String(tsValue);
    }
  }

  return { 
    kpi, wardsFiltered, rightsFiltered, trendData, lastUpdate,
    filterOptions: { years: Array.from(years).sort().reverse(), months: monthOrder.filter(m => months.has(m)) }
  };
}

// ====== VIEW: OVERVIEW ======
function getIPDOverviewDashboard(filters) {
  const data = getDashboardBaseData(filters);
  const colorDanger = 'rgba(220, 53, 69, 0.8)', colorInfo = 'rgba(13, 202, 240, 0.8)', colorPrimary = 'rgba(13, 110, 253, 0.8)', colorSuccess = 'rgba(25, 135, 84, 0.8)', colorDark = 'rgba(33, 37, 41, 0.8)', colorWarn = 'rgba(255, 193, 7, 0.8)';

  let wardMap = {};
  data.wardsFiltered.forEach(w => {
    if(!wardMap[w.ward]) wardMap[w.ward] = { cases: 0, expense: 0, comp: 0, selfPay: 0, adjrw: 0, rev: 0 };
    wardMap[w.ward].cases += w.cases; wardMap[w.ward].expense += w.expense; wardMap[w.ward].comp += w.compensation; wardMap[w.ward].selfPay += w.selfPay; wardMap[w.ward].adjrw += w.adjrw; wardMap[w.ward].rev += w.revenue;
  });
  let wardList = Object.keys(wardMap).map(k => ({ward: k, ...wardMap[k]})).sort((a,b) => b.expense - a.expense);
  
  let rows = wardList.map((w, i) => [ i + 1, w.ward, w.cases, w.expense, w.selfPay, w.comp, calcPct(w.comp, w.expense) ]);
  let table = {
    headers: ["ลำดับ", "วอร์ด", "จำนวนผู้ป่วย", "ยอด Complete", "ชำระเงินเอง", "จำนวนชดเชย", "%ชดเชย"],
    types: ["str", "str", "num", "cur", "cur", "cur", "pct"],
    rows: rows
  };

  let top15 = wardList.slice(0, 15);
  let chart1 = {
    title: 'ค่าใช้จ่าย VS เงินชดเชย (Top 15 วอร์ด)', icon: 'fa-chart-bar text-danger', type: 'bar',
    labels: top15.map(w => w.ward),
    datasets: [{ label: 'ค่าใช้จ่าย', data: top15.map(w => w.expense), backgroundColor: colorDanger }, { label: 'เงินชดเชย', data: top15.map(w => w.comp), backgroundColor: colorInfo }]
  };

  let rightMap = {};
  data.rightsFiltered.forEach(r => { rightMap[r.right_group] = (rightMap[r.right_group] || 0) + r.cases; });
  let rightSorted = Object.keys(rightMap).sort((a,b) => rightMap[b] - rightMap[a]).slice(0,6);
  let chart2 = {
    title: 'สัดส่วนเคสตามกลุ่มสิทธิ', icon: 'fa-chart-pie text-info', type: 'doughnut',
    labels: rightSorted,
    datasets: [{ data: rightSorted.map(k => rightMap[k]), backgroundColor: [colorPrimary, colorSuccess, colorDanger, colorInfo, colorWarn, colorDark] }]
  };

  let topAdj = [...wardList].sort((a,b) => b.adjrw - a.adjrw).slice(0, 10);
  let chart3 = {
    title: '10 อันดับวอร์ด ADJRW สูงสุด', icon: 'fa-sort-amount-up text-danger', type: 'bar',
    labels: topAdj.map(w => w.ward),
    datasets: [{ label: 'ADJRW รวม', data: topAdj.map(w => w.adjrw), backgroundColor: colorDark }]
  };

  let grpMap = {};
  data.wardsFiltered.forEach(w => { grpMap[w.group] = (grpMap[w.group] || 0) + w.revenue; });
  let grpSorted = Object.keys(grpMap).sort((a,b) => grpMap[b] - grpMap[a]);
  let chart4 = {
    title: 'รายรับรวม ตามกลุ่มงาน', icon: 'fa-layer-group text-success', type: 'bar',
    labels: grpSorted,
    datasets: [{ label: 'รายรับ', data: grpSorted.map(k => grpMap[k]), backgroundColor: colorSuccess }]
  };

  return { kpi: data.kpi, trendChart: data.trendData, chart1, chart2, chart3, chart4, table, filterOptions: data.filterOptions, lastUpdate: data.lastUpdate };
}

// ====== VIEW: GROUP ======
function getIPDGroupDashboard(filters) {
  const data = getDashboardBaseData(filters);
  const colorDanger = 'rgba(220, 53, 69, 0.8)', colorInfo = 'rgba(13, 202, 240, 0.8)', colorPrimary = 'rgba(13, 110, 253, 0.8)', colorSuccess = 'rgba(25, 135, 84, 0.8)', colorDark = 'rgba(33, 37, 41, 0.8)', colorWarn = 'rgba(255, 193, 7, 0.8)';

  let grpMap = {};
  data.wardsFiltered.forEach(w => {
    if(!grpMap[w.group]) grpMap[w.group] = { cases: 0, expense: 0, comp: 0, selfPay: 0, adjrw: 0, rev: 0 };
    grpMap[w.group].cases += w.cases; grpMap[w.group].expense += w.expense; grpMap[w.group].comp += w.compensation; grpMap[w.group].selfPay += w.selfPay; grpMap[w.group].adjrw += w.adjrw; grpMap[w.group].rev += w.revenue;
  });
  let grpList = Object.keys(grpMap).map(k => ({group: k, ...grpMap[k]})).sort((a,b) => b.expense - a.expense);
  
  let rows = grpList.map((g, i) => [ i + 1, g.group, g.cases, g.expense, g.selfPay, g.comp, calcPct(g.comp, g.expense), g.cases > 0 ? g.adjrw/g.cases : 0 ]);
  let table = {
    headers: ["ลำดับ", "กลุ่มงาน", "จำนวนผู้ป่วย", "ยอด Complete", "ชำระเงินเอง", "จำนวนชดเชย", "%ชดเชย", "ADJRW เฉลี่ย"],
    types: ["str", "str", "num", "cur", "cur", "cur", "pct", "num2"],
    rows: rows
  };

  let chart1 = {
    title: 'ค่าใช้จ่าย VS เงินชดเชย (กลุ่มงาน)', icon: 'fa-chart-bar text-danger', type: 'bar',
    labels: grpList.map(g => g.group),
    datasets: [{ label: 'ค่าใช้จ่าย', data: grpList.map(g => g.expense), backgroundColor: colorDanger }, { label: 'เงินชดเชย', data: grpList.map(g => g.comp), backgroundColor: colorInfo }]
  };

  let chart2 = {
    title: 'สัดส่วนผู้ป่วยตามกลุ่มงาน', icon: 'fa-chart-pie text-info', type: 'doughnut',
    labels: grpList.map(g => g.group),
    datasets: [{ data: grpList.map(g => g.cases), backgroundColor: [colorPrimary, colorSuccess, colorDanger, colorInfo, colorWarn, colorDark] }]
  };

  let grpAdj = [...grpList].sort((a,b) => b.adjrw - a.adjrw);
  let chart3 = {
    title: 'ADJRW รวมตามกลุ่มงาน', icon: 'fa-weight text-dark', type: 'bar',
    labels: grpAdj.map(g => g.group),
    datasets: [{ label: 'ADJRW รวม', data: grpAdj.map(g => g.adjrw), backgroundColor: colorDark }]
  };

  let grpRev = [...grpList].sort((a,b) => b.rev - a.rev);
  let chart4 = {
    title: 'รายรับรวม ตามกลุ่มงาน', icon: 'fa-layer-group text-success', type: 'bar',
    labels: grpRev.map(g => g.group),
    datasets: [{ label: 'รายรับ', data: grpRev.map(g => g.rev), backgroundColor: colorSuccess }]
  };

  return { kpi: data.kpi, trendChart: data.trendData, chart1, chart2, chart3, chart4, table, filterOptions: data.filterOptions, lastUpdate: data.lastUpdate };
}

// ====== VIEW: WARD ======
function getIPDWardDashboard(filters) {
  const data = getDashboardBaseData(filters);
  const colorDanger = 'rgba(220, 53, 69, 0.8)', colorInfo = 'rgba(13, 202, 240, 0.8)', colorPrimary = 'rgba(13, 110, 253, 0.8)', colorSuccess = 'rgba(25, 135, 84, 0.8)', colorDark = 'rgba(33, 37, 41, 0.8)', colorWarn = 'rgba(255, 193, 7, 0.8)';

  let wardMap = {};
  data.wardsFiltered.forEach(w => {
    if(!wardMap[w.ward]) wardMap[w.ward] = { cases: 0, expense: 0, comp: 0, selfPay: 0, adjrw: 0, rev: 0 };
    wardMap[w.ward].cases += w.cases; wardMap[w.ward].expense += w.expense; wardMap[w.ward].comp += w.compensation; wardMap[w.ward].selfPay += w.selfPay; wardMap[w.ward].adjrw += w.adjrw; wardMap[w.ward].rev += w.revenue;
  });
  let wardList = Object.keys(wardMap).map(k => ({ward: k, ...wardMap[k]})).sort((a,b) => b.expense - a.expense);
  
  let rows = wardList.map((w, i) => [ i + 1, w.ward, w.cases, w.expense, w.selfPay, w.comp, calcPct(w.comp, w.expense), w.adjrw, w.cases > 0 ? w.adjrw/w.cases : 0 ]);
  let table = {
    headers: ["ลำดับ", "วอร์ด", "จำนวนผู้ป่วย", "ยอด Complete", "ชำระเงินเอง", "จำนวนชดเชย", "%ชดเชย", "ADJRW รวม", "ADJRW เฉลี่ย"],
    types: ["str", "str", "num", "cur", "cur", "cur", "pct", "num2", "num2"],
    rows: rows
  };

  let top15 = wardList.slice(0, 15);
  let chart1 = {
    title: 'ค่าใช้จ่าย VS เงินชดเชย (Top 15)', icon: 'fa-chart-bar text-danger', type: 'bar',
    labels: top15.map(w => w.ward),
    datasets: [{ label: 'ค่าใช้จ่าย', data: top15.map(w => w.expense), backgroundColor: colorDanger }, { label: 'เงินชดเชย', data: top15.map(w => w.comp), backgroundColor: colorInfo }]
  };

  let top10C = [...wardList].sort((a,b) => b.cases - a.cases).slice(0,10);
  let chart2 = {
    title: 'สัดส่วนผู้ป่วย (Top 10 วอร์ด)', icon: 'fa-chart-pie text-info', type: 'doughnut',
    labels: top10C.map(w => w.ward),
    datasets: [{ data: top10C.map(w => w.cases), backgroundColor: [colorPrimary, colorSuccess, colorDanger, colorInfo, colorWarn, colorDark, '#6c757d', '#20c997', '#fd7e14', '#0dcaf0'] }]
  };

  let topAdj = [...wardList].sort((a,b) => b.adjrw - a.adjrw).slice(0, 10);
  let chart3 = {
    title: 'ADJRW รวมสูงสุด (Top 10)', icon: 'fa-sort-amount-up text-danger', type: 'bar',
    labels: topAdj.map(w => w.ward),
    datasets: [{ label: 'ADJRW รวม', data: topAdj.map(w => w.adjrw), backgroundColor: colorDark }]
  };

  let topRev = [...wardList].sort((a,b) => b.rev - a.rev).slice(0, 10);
  let chart4 = {
    title: 'รายรับสูงสุด (Top 10)', icon: 'fa-layer-group text-success', type: 'bar',
    labels: topRev.map(w => w.ward),
    datasets: [{ label: 'รายรับ', data: topRev.map(w => w.rev), backgroundColor: colorSuccess }]
  };

  return { kpi: data.kpi, trendChart: data.trendData, chart1, chart2, chart3, chart4, table, filterOptions: data.filterOptions, lastUpdate: data.lastUpdate };
}

// ====== VIEW: RIGHT ======
function getIPDRightDashboard(filters) {
  const data = getDashboardBaseData(filters);
  const colorDanger = 'rgba(220, 53, 69, 0.8)', colorInfo = 'rgba(13, 202, 240, 0.8)', colorPrimary = 'rgba(13, 110, 253, 0.8)', colorSuccess = 'rgba(25, 135, 84, 0.8)', colorDark = 'rgba(33, 37, 41, 0.8)', colorWarn = 'rgba(255, 193, 7, 0.8)';

  let rgMap = {};
  data.rightsFiltered.forEach(r => {
    let g = r.right_group;
    if(!rgMap[g]) rgMap[g] = { cases: 0, expense: 0, comp: 0, selfPay: 0, adjrw: 0, rev: 0 };
    rgMap[g].cases += r.cases; rgMap[g].expense += r.expense; rgMap[g].comp += r.compensation; rgMap[g].selfPay += r.selfPay; rgMap[g].adjrw += r.adjrw; rgMap[g].rev += r.revenue;
  });
  let rgList = Object.keys(rgMap).map(k => ({group: k, ...rgMap[k]})).sort((a,b) => b.expense - a.expense);
  
  let rows = rgList.map((g, i) => [ i + 1, g.group, g.cases, g.expense, g.selfPay, g.comp, calcPct(g.comp, g.expense) ]);
  let table = {
    headers: ["ลำดับ", "กลุ่มสิทธิ", "จำนวนผู้ป่วย", "ยอด Complete", "ชำระเงินเอง", "จำนวนชดเชย", "%ชดเชย"],
    types: ["str", "str", "num", "cur", "cur", "cur", "pct"],
    rows: rows
  };

  let chart1 = {
    title: 'ค่าใช้จ่าย VS เงินชดเชย (กลุ่มสิทธิ)', icon: 'fa-chart-bar text-danger', type: 'bar',
    labels: rgList.map(g => g.group),
    datasets: [{ label: 'ค่าใช้จ่าย', data: rgList.map(g => g.expense), backgroundColor: colorDanger }, { label: 'เงินชดเชย', data: rgList.map(g => g.comp), backgroundColor: colorInfo }]
  };

  let chart2 = {
    title: 'สัดส่วนผู้ป่วยตามกลุ่มสิทธิ', icon: 'fa-chart-pie text-info', type: 'doughnut',
    labels: rgList.map(g => g.group),
    datasets: [{ data: rgList.map(g => g.cases), backgroundColor: [colorPrimary, colorSuccess, colorDanger, colorInfo, colorWarn, colorDark, '#6c757d'] }]
  };

  let rgAdj = [...rgList].sort((a,b) => b.adjrw - a.adjrw);
  let chart3 = {
    title: 'ADJRW รวมตามกลุ่มสิทธิ', icon: 'fa-weight text-dark', type: 'bar',
    labels: rgAdj.map(g => g.group),
    datasets: [{ label: 'ADJRW รวม', data: rgAdj.map(g => g.adjrw), backgroundColor: colorDark }]
  };

  let rgRev = [...rgList].sort((a,b) => b.rev - a.rev);
  let chart4 = {
    title: 'รายรับรวม ตามกลุ่มสิทธิ', icon: 'fa-coins text-success', type: 'bar',
    labels: rgRev.map(g => g.group),
    datasets: [{ label: 'รายรับ', data: rgRev.map(g => g.rev), backgroundColor: colorSuccess }]
  };

  return { kpi: data.kpi, trendChart: data.trendData, chart1, chart2, chart3, chart4, table, filterOptions: data.filterOptions, lastUpdate: data.lastUpdate };
}

// --- ADMIN FUNCTIONS ---
function importIPDRawData(rows, isFirstChunk) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("RAW_IPD");
    if (!sheet) return { success: false, message: "ไม่พบชีต RAW_IPD" };
    if (!rows || rows.length === 0) return { success: false, message: "ไม่พบข้อมูลที่ต้องการนำเข้า" };
    
    // ถ้าเป็นก้อนแรก ให้ล้างข้อมูลเดิมก่อน (เริ่มจากแถวที่ 2)
    if (isFirstChunk && sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
    }

    // เขียนข้อมูลต่อท้าย
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    return { success: true, message: `นำเข้าสำเร็จ ${rows.length} รายการ` };
  } catch (e) {
    return { success: false, message: "เกิดข้อผิดพลาด: " + e.toString() };
  }
}

function writeLog(action, status, message, rowsAdded, rowsSkipped) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("LOG_IMPORT");
    if (sheet) {
      sheet.appendRow([new Date(), Session.getActiveUser().getEmail(), action, status, message, rowsAdded, rowsSkipped]);
    }
  } catch(e) {
    console.error("Failed to write log: " + e.toString());
  }
}

function clearRawData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("RAW_IPD");
    if (!sheet) return { success: false, message: "ไม่พบชีต RAW_IPD" };
    
    // ล้างข้อมูล RAW_IPD (บรรทัดที่ 2 เป็นต้นไป)
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
    }
    
    // รายชื่อชีตสรุปที่ต้องล้างตาม
    const summarySheets = ["SUMMARY_WARD", "SUMMARY_RIGHT", "SUMMARY_MAIN", "SUMMARY_ADJRW"];
    summarySheets.forEach(name => {
      const s = ss.getSheetByName(name);
      if (s && s.getLastRow() > 1) {
        s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent();
      }
    });

    // บันทึก Log ทุกครั้งที่มีการล้างข้อมูล
    writeLog("Clear All Data", "SUCCESS", "แอดมินทำการล้างข้อมูลดิบและสรุปผลทั้งหมด", 0, 0);

    return { success: true, message: "ล้างข้อมูลดิบและ Summary ทั้งหมดแล้ว" };
  } catch (e) {
    // บันทึก Log กรณีเกิด Error
    writeLog("Clear All Data", "FAILED", e.toString(), 0, 0);
    return { success: false, message: "เกิดข้อผิดพลาดในการล้างข้อมูล: " + e.toString() };
  }
}

// ฟังก์ชันตรวจสอบรหัสผ่าน Admin
function verifyAdminPassword(password) {
  const props = PropertiesService.getScriptProperties();
  const ADMIN_PASS = props.getProperty('ADMIN_PASS'); // ดึงค่าจากชื่อที่คุณตั้งไว้
  
  if (password === ADMIN_PASS) {
    return { success: true };
  } else {
    return { success: false, message: "รหัสผ่านไม่ถูกต้อง" };
  }
}
