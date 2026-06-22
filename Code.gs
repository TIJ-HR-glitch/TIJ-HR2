/**
 * TIJ HR INTEGRATED SYSTEM - MANPOWER REPORT INTEGRATION (Code.gs)
 */
const CONFIG = {
  SS_ID: SpreadsheetApp.getActiveSpreadsheet().getId(),
  SHEET_NAME: "mst_employee",
  REQUEST_SHEET: "trn_requests",
  MANPOWER_SHEET: "Manpower_Report" // เพิ่มการเชื่อมต่อชีตกรอบอัตรากำลัง
};

// อ้างอิงตำแหน่งคอลัมน์ของชีต mst_employee
const COL = {
  EMP_ID: 0,         // A
  OFFICE: 2,         // C (สำนัก)
  CONTRACT: 3,       // D (ประเภท Contract)
  SERVICE_Y: 19,     // T (อายุงานปี)
  SERVICE_M: 20,     // U (อายุงานเดือน)
  SERVICE_D: 21,     // V (อายุงานวัน)
  APPROVER_MAIL: 23, // X (หัวหน้างาน - Supervisor)
  AGE_Y: 26,         // AA (อายุตัวปี)
  AGE_M: 27,         // AB (อายุตัวเดือน)
  AGE_D: 28,         // AC (อายุตัววัน)
  JOB_LEVEL: 34      // AI (Job Level)
};

function doGet(e) {
  if (e.parameter.action && e.parameter.id) {
    return handleApproval(e.parameter.action, e.parameter.id, e.parameter.token);
  }
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle("TIJ HR Integrated Portal")
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInitialData() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SS_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    
    let stats = {
      headcount: 0,
      byOffice: {},
      byContract: {},
      byJobLevel: {},
      avgServiceY: 0,
      avgAgeY: 0,
      manpowerModel: {} // สำหรับเก็บข้อมูลกรอบอัตรากำลัง
    };

    let totalServiceDays = 0;
    let totalAgeDays = 0;

    // 1. ดึงข้อมูลพนักงานปัจจุบันจริง (Actual)
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[COL.EMP_ID]) continue;

      stats.headcount++;
      
      const office = r[COL.OFFICE] ? r[COL.OFFICE].toString().trim() : "ไม่ระบุสำนัก";
      stats.byOffice[office] = (stats.byOffice[office] || 0) + 1;
      
      const contract = r[COL.CONTRACT] ? r[COL.CONTRACT].toString().trim() : "ไม่ระบุประเภท";
      stats.byContract[contract] = (stats.byContract[contract] || 0) + 1;

      const jobLevel = r[COL.JOB_LEVEL] ? r[COL.JOB_LEVEL].toString().trim() : "ไม่ระบุระดับ";
      stats.byJobLevel[jobLevel] = (stats.byJobLevel[jobLevel] || 0) + 1;
      
      totalServiceDays += ((parseInt(r[COL.SERVICE_Y]) || 0) * 365) + ((parseInt(r[COL.SERVICE_M]) || 0) * 30) + (parseInt(r[COL.SERVICE_D]) || 0);
      totalAgeDays += ((parseInt(r[COL.AGE_Y]) || 0) * 365) + ((parseInt(r[COL.AGE_M]) || 0) * 30) + (parseInt(r[COL.AGE_D]) || 0);
    }
    
    if (stats.headcount > 0) {
      stats.avgServiceY = ((totalServiceDays / stats.headcount) / 365).toFixed(1);
      stats.avgAgeY = Math.round((totalAgeDays / stats.headcount) / 365);
    }

    // 2. ดึงข้อมูลกรอบอัตรากำลังจากชีต Manpower_Report
    const mpSheet = ss.getSheetByName(CONFIG.MANPOWER_SHEET);
    if (mpSheet) {
      const mpData = mpSheet.getDataRange().getValues();
      // ลูปอ่านกรอบ: Col B (Index 1) คือ Office, Col D (Index 3) คือ Permanent Model, Col E (Index 4) คือ Contract Model
      for (let k = 1; k < mpData.length; k++) {
        const mpOffice = mpData[k][1] ? mpData[k][1].toString().trim() : "";
        if (!mpOffice) continue;
        
        stats.manpowerModel[mpOffice] = {
          permanentModel: parseInt(mpData[k][3]) || 0,
          contractModel: parseInt(mpData[k][4]) || 0
        };
      }
    }
    
    return { success: true, stats: stats };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// ฟังก์ชันอื่นๆ คงเดิมเพื่อความเสถียรของระบบ
function getApproverByEmpId(empId) {
  const sheet = SpreadsheetApp.openById(CONFIG.SS_ID).getSheetByName(CONFIG.SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.EMP_ID].toString().trim() === empId.toString().trim()) {
      return { 
        email: data[i][COL.APPROVER_MAIL] ? data[i][COL.APPROVER_MAIL].toString().trim() : null,
        name: data[i][5] ? data[i][5].toString().trim() : "ไม่ระบุชื่อ"
      };
    }
  }
  return null;
}

function submitAnyRequest(payload) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SS_ID);
    let sheet = ss.getSheetByName(CONFIG.REQUEST_SHEET) || ss.insertSheet(CONFIG.REQUEST_SHEET);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["ID", "Type", "Emp ID", "Emp Name", "Details", "Amount", "Status", "Approver", "Token", "Created At"]);
    }
    const approverInfo = getApproverByEmpId(payload.empId);
    if (!approverInfo) return "❌ ไม่พบรหัสพนักงานนี้ในระบบฐานข้อมูล";
    if (!approverInfo.email) return "⚠️ พนักงานท่านนี้ไม่มีข้อมูลอีเมลหัวหน้างานใน Column X";

    const reqId = "REQ-" + Utilities.formatDate(new Date(), "GMT+7", "yyyyMMdd-HHmmss");
    const token = Utilities.getUuid();
    sheet.appendRow([reqId, payload.type, payload.empId, payload.empName, payload.details, payload.amount || 0, "Pending", approverInfo.email, token, new Date()]);
    sendSmartEmail(reqId, payload, approverInfo, token);
    return `✅ ส่งคำขอประเภท [${payload.type}] ไปยังอีเมลหัวหน้างาน (${approverInfo.email}) เรียบร้อยแล้ว`;
  } catch (err) { return "เกิดข้อผิดพลาด: " + err.toString(); }
}

function sendSmartEmail(id, payload, approver, token) {
  const url = ScriptApp.getService().getUrl();
  const html = `<div style="font-family:sans-serif; max-width:600px; padding:20px; border:1px solid #d6cfc4; background-color:#faf7f2; border-radius:8px;"><h2 style="color:#0d2240; border-bottom:3px solid #e85d26; padding-bottom:10px;">ระบบพิจารณาอนุมัติคำขอ HR</h2><p>เรียน หัวหน้างาน</p><p>รายละเอียดคำขอออนไลน์:</p><div style="background:white; padding:15px; border:1px solid #e8e3da; border-radius:5px; margin:15px 0;"><p><b>ประเภทคำขอ:</b> ${payload.type}</p><p><b>ผู้ยื่น:</b> ${payload.empName} (${payload.empId})</p><p><b>รายละเอียด:</b> ${payload.details}</p>${payload.amount ? `<p><b>งบประมาณ:</b> <span style="color:#e85d26; font-weight:bold;">${Number(payload.amount).toLocaleString()} บาท</span></p>` : ''}</div><div style="text-align:center; margin-top:25px;"><a href="${url}?action=approve&id=${id}&token=${token}" style="background-color:#0d2240; color:white; padding:12px 30px; text-decoration:none; border-radius:5px; margin-right:15px; font-weight:bold; display:inline-block;">อนุมัติ</a><a href="${url}?action=reject&id=${id}&token=${token}" style="background-color:#e85d26; color:white; padding:12px 30px; text-decoration:none; border-radius:5px; font-weight:bold; display:inline-block;">ปฏิเสธ</a></div></div>`;
  MailApp.sendEmail({ to: approver.email, subject: `[ขออนุมัติแบบฟอร์ม] ${payload.type} - ${payload.empName}`, htmlBody: html });
}

function handleApproval(action, id, token) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REQUEST_SHEET);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id && data[i][8] === token) {
      if (data[i][6] !== "Pending") return HtmlService.createHtmlOutput("<h3>⚠️ รายการนี้ทำรายการไปแล้วก่อนหน้านี้</h3>");
      const status = action === 'approve' ? 'Approved' : 'Rejected';
      sheet.getRange(i + 1, 7).setValue(status);
      return HtmlService.createHtmlOutput(`<div style='font-family:sans-serif; text-align:center; padding:50px; color:#0d2240;'><h2>บันทึกผลการพิจารณา [${status}] เรียบร้อยแล้ว ขอบคุณค่ะ</h2></div>`);
    }
  }
}
