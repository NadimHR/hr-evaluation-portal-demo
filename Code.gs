/**
 * Employee Performance Evaluation System — Google Apps Script backend
 * Developed by Md Nadim Hossain
 *
 * Quick start (in the bound spreadsheet):
 *   1. Run setupDemo()  -> builds every tab and loads demo data
 *   2. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone)
 *   3. Paste the /exec URL into API_URL in the portal (index.html)
 * Optional: run installDailyReset() so the public demo resets every night.
 */

// Drive folder for PDF reports and supporting documents (created automatically)
function reportsFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("REPORTS_FOLDER_ID");
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const folder = DriveApp.createFolder("Performance Evaluation Reports");
  props.setProperty("REPORTS_FOLDER_ID", folder.getId());
  return folder;
}

// Run once to grant Drive / Gmail permissions
function setupPermissions() {
  const folder = reportsFolder_();
  folder.createFile("System_Auth_Test.txt", "You can delete this file. It only confirms write permissions.");
  console.log("SUCCESS! Permissions granted. Reports folder: " + folder.getUrl());
}

// Spreadsheet used as the database. Leave SPREADSHEET_ID empty when the script is bound to the sheet.
const SPREADSHEET_ID = "1nxB3yqnK20OIlZ7H9ZdmXwiTyCFS_3CrewIE_rVAGBQ";
function getSS_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  return active || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function isDemoMode_() { return regGetSetting_("Demo_Mode", "No").toLowerCase() === "yes"; }
function orgName_() { return regGetSetting_("Organization_Name", "Demo Company Ltd."); }

function doPost(e) {
  let output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.JSON);

  try {
    let request = JSON.parse(e.postData.contents);
    let action = request.action;
    let result;

    if (action === 'getSettings') result = getSystemSettings();
    else if (action === 'getEmployee') result = getEmployeeForEval(request.employeeId);
    else if (action === 'getEvaluator') result = getEvaluatorInfo(request.evalId, request.employeeId);
    else if (action === 'sendOtp') result = sendOtpToEmail(request.employeeId ? regSupervisorOf_(request.employeeId).email : request.email);
    else if (action === 'verifyOtp') result = verifyOtp(request.email, request.otp);
    else if (action === 'submit') result = submitEvaluation(request.formData);
    else result = { error: "Unknown action" };

    output.setContent(JSON.stringify({ status: "success", data: result }));
  } catch (error) {
    output.setContent(JSON.stringify({ status: "error", message: error.message }));
  }

  return output;
}

function doGet() {
  return ContentService.createTextOutput("Performance Evaluation API is running.");
}

function initializeSystem() {
  const ss = getSS_();

  let evalSheet = ss.getSheetByName("Evaluation Data");
  if (!evalSheet) {
    evalSheet = ss.insertSheet("Evaluation Data");
  } else {
    evalSheet.getRange("A1:AH1").clearContent();
  }

  const headers = [
    "Timestamp", "Employee ID", "Employee Name", "Official Designation", "Evaluated As (Criteria Used)", "Department", "Evaluator Name",
    "Degree Name", "Institution/Board", "Group/Major", "Passing Year", "Result",
    "Criterion 1", "Score 1", "Criterion 2", "Score 2", "Criterion 3", "Score 3",
    "Criterion 4", "Score 4", "Criterion 5", "Score 5", "Criterion 6", "Score 6",
    "Criterion 7", "Score 7", "Criterion 8", "Score 8", "Criterion 9", "Score 9",
    "Average Score", "Supervisor Remarks", "Exceptional Contribution", "Supporting Doc URL", "Supervisor Email"
  ];
  evalSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  evalSheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e3f2fd");

  let settingsSheet = ss.getSheetByName("Settings");
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet("Settings");
    settingsSheet.appendRow(["Key", "Value"]);
  }

  let criteriaSheet = ss.getSheetByName("Criteria Database");
  if (!criteriaSheet) {
    criteriaSheet = ss.insertSheet("Criteria Database");
  } else {
    criteriaSheet.clear();
  }

  const critHeaders = ["Designation", "Criteria 1", "Criteria 2", "Criteria 3", "Criteria 4", "Criteria 5", "Criteria 6", "Criteria 7", "Criteria 8", "Criteria 9"];
  criteriaSheet.appendRow(critHeaders);
  criteriaSheet.getRange("A1:J1").setFontWeight("bold").setBackground("#e3f2fd");

  const coreValue1 = "Behavior, Work Ethics, Attendance & Punctuality (আচরণ, কাজের প্রতি একাগ্রতা, উপস্থিতি এবং সময়ানুবর্তিতা)";
  const coreValue2 = "Office Uniform and ID card use compliance (অফিসের ইউনিফর্ম ও আইডি কার্ড ব্যবহারের নিয়ম মেনে চলা)";

  const criteriaMapping = [
    ["Office Assistant", "Delivering files and documents between offices (অফিসের ফাইল ও কাগজপত্র ঠিক জায়গায় পৌঁছে দেওয়া)", "Opening, closing and tidying rooms (রুম খোলা, বন্ধ করা ও গুছিয়ে রাখা)", "Cleaning desks and basic equipment (ডেস্ক ও সাধারণ যন্ত্রপাতি পরিষ্কার রাখা)", "Supplying office stationery (প্রয়োজনীয় স্টেশনারি সরবরাহ করা)", "Guest hospitality (অতিথিদের আপ্যায়ন করা)", "Meeting room preparation (মিটিং রুম প্রস্তুত করা)", "Following instructions promptly (দ্রুত নির্দেশনা অনুযায়ী কাজ করা)", coreValue1, coreValue2],
    ["Administrative Assistant", "Office management and documentation (অফিস ব্যবস্থাপনা ও নথিপত্র ঠিক রাখা)", "Data entry accuracy (সঠিকভাবে ডাটা এন্ট্রি করা)", "Meeting coordination and scheduling (মিটিং ও শিডিউল সমন্বয় করা)", "Office logistics management (অফিসের লজিস্টিকস ম্যানেজ করা)", "Visitor and stakeholder support (অতিথি ও সংশ্লিষ্টদের সহায়তা করা)", "Communication and coordination (সবার সাথে যোগাযোগ ও সমন্বয় রাখা)", "Confidentiality and event support (গোপনীয়তা বজায় রাখা ও ইভেন্টে সহায়তা করা)", coreValue1, coreValue2],
    ["Office Staff", "Handling files and correspondence (ফাইল ও চিঠিপত্র সামলানো)", "Maintaining a clean workspace (কর্মস্থল পরিষ্কার রাখা)", "Supporting daily office operations (দৈনন্দিন অফিস কাজে সহায়তা করা)", "Inventory of office supplies (অফিস সামগ্রীর হিসাব রাখা)", "Courtesy towards visitors (অতিথিদের সাথে সৌজন্যমূলক আচরণ)", "Timely task completion (সময়মতো কাজ শেষ করা)", "Teamwork (দলগতভাবে কাজ করা)", coreValue1, coreValue2],
    ["Records Assistant", "Filing and indexing records (রেকর্ড ফাইল ও সূচি করে রাখা)", "Retrieving documents on request (চাহিদা অনুযায়ী নথি খুঁজে দেওয়া)", "Digital record keeping (ডিজিটাল রেকর্ড সংরক্ষণ)", "Records inventory and audit (রেকর্ডের হিসাব ও যাচাই)", "Protecting confidential records (গোপনীয় রেকর্ড সুরক্ষিত রাখা)", "Archive room upkeep (আর্কাইভ রুম গুছিয়ে রাখা)", "Assisting colleagues with information (সহকর্মীদের তথ্য দিয়ে সহায়তা)", coreValue1, coreValue2],
    ["Driver", "Safe and defensive driving (নিরাপদে ও সতর্কভাবে গাড়ি চালানো)", "Following traffic laws (ট্রাফিক আইন মেনে চলা)", "Daily vehicle inspection (প্রতিদিন গাড়ি চেক করা)", "Vehicle cleanliness and upkeep (গাড়ি পরিষ্কার ও ঠিক রাখা)", "Fuel and trip log maintenance (জ্বালানি ও ট্রিপের হিসাব রাখা)", "Punctual pick-up and drop-off (সময়মতো আনা-নেওয়া করা)", "Courteous behaviour with passengers (যাত্রীদের সাথে ভদ্র আচরণ)", coreValue1, coreValue2],
    ["Electrician", "Electrical installation work (বৈদ্যুতিক সংযোগ ও স্থাপন)", "Fault finding and repair (বৈদ্যুতিক সমস্যা খুঁজে বের করা ও ঠিক করা)", "Preventive maintenance (নিয়মিত রক্ষণাবেক্ষণ)", "Electrical safety compliance (বৈদ্যুতিক নিরাপত্তা মেনে চলা)", "Generator and power backup checks (জেনারেটর ও ব্যাকআপ চেক)", "Tool and material management (যন্ত্রপাতি ও মালামালের হিসাব)", "Quick response to complaints (অভিযোগে দ্রুত সাড়া দেওয়া)", coreValue1, coreValue2],
    ["Plumber", "Pipe and fixture installation (পাইপ ও ফিটিংস স্থাপন)", "Leak detection and repair (লিক খুঁজে বের করা ও মেরামত)", "Drainage maintenance (ড্রেনেজ রক্ষণাবেক্ষণ)", "Water pump and tank checks (পানির পাম্প ও ট্যাংক চেক)", "Preventive maintenance rounds (নিয়মিত রক্ষণাবেক্ষণ রাউন্ড)", "Material usage records (মালামাল ব্যবহারের হিসাব)", "Quick response to complaints (অভিযোগে দ্রুত সাড়া দেওয়া)", coreValue1, coreValue2],
    ["Technician", "Specialised repair and diagnostics (বিশেষায়িত যন্ত্রের ত্রুটি নির্ণয় ও মেরামত)", "Preventive maintenance (নষ্ট হওয়ার আগেই নিয়মিত রক্ষণাবেক্ষণ)", "Equipment installation (যন্ত্রপাতি স্থাপন)", "Safety procedures (নিরাপত্তা নিয়ম মেনে কাজ করা)", "Maintenance records (রক্ষণাবেক্ষণের রেকর্ড রাখা)", "Spare parts management (খুচরা যন্ত্রাংশের হিসাব)", "Problem solving (সমস্যা সমাধানের দক্ষতা)", coreValue1, coreValue2],
    ["IT Staff", "Hardware and peripheral support (হার্ডওয়্যার ও পেরিফেরাল সাপোর্ট)", "Network troubleshooting (নেটওয়ার্ক সমস্যা সমাধান)", "Software installation and updates (সফটওয়্যার ইনস্টল ও আপডেট)", "Meeting room AV setup (মিটিং রুমের অডিও-ভিডিও সেটআপ)", "User support and helpdesk (ব্যবহারকারীদের সহায়তা)", "IT asset records (আইটি সম্পদের হিসাব)", "Data backup routines (নিয়মিত ডাটা ব্যাকআপ)", coreValue1, coreValue2],
    ["IT Assistant", "Desktop support (ডেস্কটপ সাপোর্ট)", "Printer and scanner support (প্রিন্টার ও স্ক্যানার সাপোর্ট)", "Basic network checks (সাধারণ নেটওয়ার্ক চেক)", "Account and password resets (অ্যাকাউন্ট ও পাসওয়ার্ড রিসেট)", "Ticket logging and follow-up (টিকেট লিপিবদ্ধ ও ফলো-আপ)", "Equipment setup for events (ইভেন্টের যন্ত্রপাতি সেটআপ)", "Documentation of fixes (সমাধানের নথি রাখা)", coreValue1, coreValue2],
    ["Security Guard", "Access control at entry points (প্রবেশপথে নিয়ন্ত্রণ)", "Patrolling and vigilance (টহল ও সতর্ক নজরদারি)", "Visitor registration (অতিথি নিবন্ধন)", "Incident reporting (ঘটনার রিপোর্ট দেওয়া)", "Emergency response (জরুরি অবস্থায় সাড়া দেওয়া)", "Monitoring CCTV (সিসিটিভি পর্যবেক্ষণ)", "Rule compliance enforcement (নিয়মকানুন মানতে সহায়তা)", coreValue1, coreValue2],
    ["Nurse", "First aid and basic care (প্রাথমিক চিকিৎসা ও সেবা)", "Health record keeping (স্বাস্থ্য রেকর্ড রাখা)", "Medicine stock management (ওষুধের মজুত ব্যবস্থাপনা)", "Hygiene and infection control (পরিচ্ছন্নতা ও সংক্রমণ নিয়ন্ত্রণ)", "Emergency referral (জরুরি ক্ষেত্রে রেফার করা)", "Health awareness support (স্বাস্থ্য সচেতনতায় সহায়তা)", "Compassionate communication (সহানুভূতিশীল যোগাযোগ)", coreValue1, coreValue2],
    ["Lift Operator", "Safe lift operation (নিরাপদে লিফট পরিচালনা)", "Passenger assistance (যাত্রীদের সহায়তা)", "Load and capacity control (ধারণক্ষমতা নিয়ন্ত্রণ)", "Daily lift checks (প্রতিদিন লিফট চেক)", "Fault reporting (ত্রুটি রিপোর্ট করা)", "Emergency procedures (জরুরি পদ্ধতি মেনে চলা)", "Lift cleanliness (লিফট পরিষ্কার রাখা)", coreValue1, coreValue2],
    ["Support Staff", "Assisting daily operations (দৈনন্দিন কাজে সহায়তা)", "Moving and arranging materials (মালামাল সরানো ও গুছানো)", "Cleanliness of assigned area (নির্ধারিত এলাকা পরিষ্কার রাখা)", "Event setup support (ইভেন্ট সেটআপে সহায়তা)", "Following instructions (নির্দেশনা মেনে কাজ করা)", "Timely task completion (সময়মতো কাজ শেষ করা)", "Teamwork (দলগতভাবে কাজ করা)", coreValue1, coreValue2],
    ["DEFAULT", "Job knowledge and skill (কাজের জ্ঞান ও দক্ষতা)", "Task accuracy and quality (নির্ভুল ও মানসম্মত কাজ)", "Productivity (কাজের গতি ও পরিমাণ)", "Initiative (নিজ উদ্যোগে কাজ করা)", "Communication (যোগাযোগ দক্ষতা)", "Teamwork (দলগতভাবে কাজ করা)", "Adaptability (পরিবর্তনের সাথে মানিয়ে নেওয়া)", coreValue1, coreValue2]
  ];

  criteriaSheet.getRange(2, 1, criteriaMapping.length, 10).setValues(criteriaMapping);
  criteriaSheet.autoResizeColumns(1, 10);
}

function getSystemSettings() {
  const ss = getSS_();
  const sheet = ss.getSheetByName("Settings");
  if (!sheet) return "";
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "Instruction_Bengali") return data[i][1];
  }
  return "";
}

function getEmployeeForEval(employeeId) {
  const ss = getSS_();

  const evalSheet = ss.getSheetByName("Evaluation Data");
  if (evalSheet) {
    const evalData = evalSheet.getDataRange().getValues();
    for (let i = 1; i < evalData.length; i++) {
      if (evalData[i][1] == employeeId) {
        return { error: "An evaluation for this Employee ID has already been completed and submitted. (এই কর্মী আইডির মূল্যায়ন ইতিমধ্যে জমা দেওয়া হয়েছে।)" };
      }
    }
  }

  const empSheet = ss.getSheetByName("Employee Data");
  const empData = empSheet.getDataRange().getDisplayValues();
  let empRecord = null;

  for (let i = 1; i < empData.length; i++) {
    if (empData[i][0] == employeeId) {

      // ELIGIBILITY CHECK
      let status = empData[i][5] ? empData[i][5].toString().trim().toLowerCase() : "";
      let joinDateStr = empData[i][7];
      // HR-approved exceptions (Settings > Eligibility_Exception_IDs): skip category and tenure checks
      const eligExempt = regEligibilityExceptions_().indexOf(String(empData[i][0]).trim()) !== -1;

      const eligibleCats = regGetSetting_("Eligible_Categories", "Probation").toLowerCase().split(/\s*,\s*/).filter(String);
      if (!eligExempt && eligibleCats.indexOf(status) === -1) {
        return { error: `Employee is not eligible for this evaluation (Category: ${empData[i][5]}). Only employees listed for job confirmation can be evaluated here. (এই মূল্যায়ন শুধুমাত্র তালিকাভুক্ত কর্মীদের জন্য।)` };
      }

      if (joinDateStr && !eligExempt) {
        let dateString = joinDateStr.toString().trim();
        let parts = dateString.split(/[-/.]/);
        let joinDate;

        if (parts.length === 3) {
          let day = parseInt(parts[0], 10);
          let month = parseInt(parts[1], 10) - 1;
          let year = parseInt(parts[2], 10);
          if (year < 100) year += 2000;
          joinDate = new Date(year, month, day);
        } else {
          joinDate = new Date(dateString);
        }

        const effStr = regGetSetting_("Effective_Date", "01-12-2026");
        const minMonths = parseInt(regGetSetting_("Min_Tenure_Months", "10"), 10) || 0;
        const eff = regParseDate_(effStr) || new Date();
        let cutoffDate = new Date(eff.getFullYear(), eff.getMonth() - minMonths, eff.getDate());

        if (joinDate > cutoffDate) {
          return { error: `Employee is not eligible yet: less than ${minMonths} months of service on ${effStr}. (এই কর্মী এখনো মূল্যায়নের জন্য যোগ্য নন — প্রয়োজনীয় চাকরির মেয়াদ পূর্ণ হয়নি।)` };
        }
      }

      let evalAs = (empData[i][10] && empData[i][10].trim() !== "") ? empData[i][10].trim() : empData[i][2];

      empRecord = {
        id: empData[i][0],
        name: empData[i][1],
        designation: empData[i][2],
        evalDesignation: evalAs,
        department: empData[i][3],
        joiningDate: empData[i][7],
        tenure: calculateTenure(empData[i][7]),
        supervisor: empData[i][9]
      };
      try { Object.assign(empRecord, regEmployeeExtras_(empData[i])); } catch (err) { console.log("extras: " + err); }
      break;
    }
  }

  if (!empRecord) return { error: "Employee ID not found. Please check and try again. (কর্মী আইডি পাওয়া যায়নি। চেক করে আবার চেষ্টা করুন।)" };

  const critSheet = ss.getSheetByName("Criteria Database");
  if(critSheet) {
    const critData = critSheet.getDataRange().getValues();
    let criteriaList = [];

    for (let i = 1; i < critData.length; i++) {
      if (critData[i][0].toString().toLowerCase() === empRecord.evalDesignation.toLowerCase()) {
        criteriaList = critData[i].slice(1).filter(String);
        break;
      }
    }
    if (criteriaList.length === 0) {
      for (let i = 1; i < critData.length; i++) {
        if (critData[i][0] === "DEFAULT") {
          criteriaList = critData[i].slice(1).filter(String);
          break;
        }
      }
    }
    empRecord.criteria = criteriaList;
  }
  return empRecord;
}

function getEvaluatorInfo(evalId, employeeId) {
  // Only the assigned supervisor of this employee may evaluate
  let sup = null;
  if (employeeId) {
    sup = regSupervisorOf_(employeeId);
    if (!sup) return { error: "Please search the employee first. (প্রথমে কর্মীর আইডি দিয়ে খুঁজুন।)" };
    const given = String(evalId || "").replace(/[^0-9]/g, "");
    if (!sup.id || given !== sup.id) {
      return { error: "Only the assigned supervisor of this employee (" + sup.name + ") can perform this evaluation. For any problem, please contact HR. (শুধুমাত্র সংশ্লিষ্ট সুপারভাইজার এই মূল্যায়ন করতে পারবেন। কোনো সমস্যায় এইচআর-এর সাথে যোগাযোগ করুন।)" };
    }
    if (!sup.email) {
      return { error: "No official email is recorded for you. Please contact HR. (আপনার অফিশিয়াল ইমেইল রেকর্ডে নেই। এইচআর-এর সাথে যোগাযোগ করুন।)" };
    }
  }
  const info = getEvaluatorInfoFromDirectory_(evalId);
  if (sup) {
    if (info.error) return { name: sup.name, designation: "Supervisor", department: "N/A", email: sup.email };
    info.email = sup.email;
  }
  return info;
}

function regSupervisorOf_(employeeId) {
  const row = regFindEmpRow_(employeeId);
  if (!row) return null;
  const supText = String(row[9] || "");
  const m = supText.match(/\((\d+)\)\s*$/) || supText.match(/(\d{6,})/);
  return {
    id: m ? m[1] : "",
    name: supText.replace(/\(\s*\d+\s*\)\s*$/, "").trim(),
    email: String(row[20] || "").trim().toLowerCase()
  };
}

function getEvaluatorInfoFromDirectory_(evalId) {
  // Looks up the evaluator in the "Supervisor Directory" tab (ID | Name | Designation | Department | Email)
  try {
    const sh = getSS_().getSheetByName("Supervisor Directory");
    if (!sh) return { error: "Supervisor Directory tab not found." };
    const data = sh.getDataRange().getDisplayValues();
    const searchId = evalId.toString().replace(/[^a-zA-Z0-9]/g, '');
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().replace(/[^a-zA-Z0-9]/g, '') === searchId) {
        return {
          name: data[i][1] ? data[i][1].toString().trim() : "N/A",
          designation: data[i][2] ? data[i][2].toString().trim() : "N/A",
          department: data[i][3] ? data[i][3].toString().trim() : "N/A"
        };
      }
    }
    return { error: "ID not found in the database. (আইডি ডাটাবেসে পাওয়া যায়নি।)" };
  } catch (e) {
    return { error: "System Error: " + e.message };
  }
}

function calculateTenure(joinDateStr) {
  if (!joinDateStr) return "N/A";
  let dateString = joinDateStr.toString().trim();
  let parts = dateString.split(/[-/.]/);

  let start;
  if (parts.length === 3) {
    let day = parseInt(parts[0], 10);
    let month = parseInt(parts[1], 10) - 1;
    let year = parseInt(parts[2], 10);
    if (year < 100) year += 2000;
    start = new Date(year, month, day);
  } else {
    start = new Date(dateString);
  }

  if (isNaN(start.getTime())) return "Invalid Date";

  const end = regParseDate_(regGetSetting_("Effective_Date", "01-12-2026")) || new Date(); // tenure as of the effective date
  let years = end.getFullYear() - start.getFullYear();
  let months = end.getMonth() - start.getMonth();
  let days = end.getDate() - start.getDate();

  if (days < 0) months--;
  if (months < 0) { years--; months += 12; }

  let yStr = years === 1 ? "Year" : "Years";
  let mStr = months === 1 ? "Month" : "Months";
  return `${years} ${yStr} ${months} ${mStr}`;
}

function sendOtpToEmail(email) {
  if (!email) return { success: false, message: "Email is missing." };

  // Clean the email to prevent mismatches
  const safeEmail = String(email).trim().toLowerCase();

  // Generate OTP
  const otp = Math.floor(100000 + Math.random() * 900000).toString();

  // Create a unique key for THIS SPECIFIC attempt.
  // This solves both the "shared email" problem AND the "concurrent user" crash problem.
  const uniqueKey = "OTP_" + safeEmail + "_" + otp;

  // Save to permanent storage. We set the value to the current timestamp.
  const now = new Date().getTime();
  PropertiesService.getScriptProperties().setProperty(uniqueKey, now.toString());

  if (isDemoMode_()) {
    return { success: true, demo: true, demoOtp: otp,
             message: "Demo mode: your OTP is " + otp + " (in a live setup it is emailed to the supervisor)." };
  }

  const subject = "Verification OTP - Performance Evaluation System";
  const body = `Your One-Time Password (OTP) for submitting the performance evaluation is: ${otp}\n\nThis OTP is valid for 10 minutes.`;

  try {
    GmailApp.sendEmail(safeEmail, subject, body);
    return { success: true, message: "OTP sent successfully." };
  } catch (e) {
    return { success: false, message: "Failed to send email. Error: " + e.message };
  }
}

function verifyOtp(email, enteredOtp) {
  if (!email || !enteredOtp) return false;

  const safeEmail = String(email).trim().toLowerCase();
  const safeOtp = String(enteredOtp).trim();
  const uniqueKey = "OTP_" + safeEmail + "_" + safeOtp;

  // Try to find this exact Email + OTP combination in permanent storage
  const timestampStr = PropertiesService.getScriptProperties().getProperty(uniqueKey);

  if (timestampStr) {
    const timestamp = parseInt(timestampStr, 10);
    const now = new Date().getTime();

    // Check if less than 10 minutes (600,000 milliseconds) have passed
    if (now - timestamp <= 600000) {
      // It is valid and hasn't expired. Delete it so it can't be used twice.
      PropertiesService.getScriptProperties().deleteProperty(uniqueKey);
      return true;
    } else {
      // It expired. Clean it up.
      PropertiesService.getScriptProperties().deleteProperty(uniqueKey);
    }
  }

  return false;
}

function submitEvaluation(formData) {
  const ss = getSS_();
  const targetSheet = ss.getSheetByName("Evaluation Data");

  const evalData = targetSheet.getDataRange().getValues();
  for (let i = 1; i < evalData.length; i++) {
    if (evalData[i][1] == formData.empId) {
      return { success: false, message: "Duplicate Entry: This evaluation has already been submitted." };
    }
  }

  const regSup = regSupervisorOf_(formData.empId);
  if (!regSup || String(formData.evaluatorId || "").replace(/[^0-9]/g, "") !== regSup.id ||
      String(formData.supervisorEmail || "").trim().toLowerCase() !== regSup.email) {
    return { success: false, message: "Only the assigned supervisor of this employee can submit this evaluation, using the official email on record. Please contact HR." };
  }

  let docUrl = "N/A";
  if (formData.docBase64) {
    try {
      const folder = reportsFolder_();
      const blob = Utilities.newBlob(Utilities.base64Decode(formData.docBase64), 'application/pdf', `${formData.empId}_Exceptional_Contribution.pdf`);
      const file = folder.createFile(blob);
      docUrl = file.getUrl();
    } catch(e) {
      docUrl = "Error saving file: " + e.message;
    }
  }

  let scoresOutput = [];
  let pdfCriteriaRows = "";
  let totalScore = 0;
  let scoreCount = 0;

  for (let i = 0; i < 9; i++) {
    let crit = formData.criteriaList[i] || "N/A";
    let score = formData.scores[i] || "N/A";
    scoresOutput.push(crit);
    scoresOutput.push(score);

    if(crit !== "N/A") {
      let parts = crit.split('(');
      let enText = parts[0].trim();
      let bnText = parts.length > 1 ? "(" + parts[1] : "";

      pdfCriteriaRows += `<tr>
        <td style="border: 1px solid #ddd; padding: 3px 5px; font-size: 9px; line-height: 1.2;">
          <strong>${enText}</strong><br><span style="color: #444; font-size: 8px;">${bnText}</span>
        </td>
        <td style="border: 1px solid #ddd; padding: 3px 5px; text-align: center; font-weight: bold; font-size: 10px; color: #000;">${score}</td>
      </tr>`;

      if(score && !isNaN(score)) {
        totalScore += parseInt(score, 10);
        scoreCount++;
      }
    }
  }

  let overallScoreRow = "";
  if (scoreCount > 0) {
    let average = totalScore / scoreCount;
    let roundedAverage = Math.round(average);
    let comment = "";

    switch(roundedAverage) {
      case 1: comment = "Unsatisfactory (অসন্তোষজনক): Performance does not meet job requirements. (কাজের মান আশানুরূপ নয়।)"; break;
      case 2: comment = "Needs Improvement (উন্নতি প্রয়োজন): Performance occasionally meets job requirements but needs development. (মাঝে মাঝে ঠিকভাবে কাজ করে তবে আরও উন্নতি প্রয়োজন।)"; break;
      case 3: comment = "Meets Expectations (প্রত্যাশা পূরণ): Performance consistently meets job requirements. (সবসময় ঠিকঠাকভাবে নিজের দায়িত্ব পালন করে।)"; break;
      case 4: comment = "Exceeds Expectations (প্রত্যাশার চেয়ে ভালো): Performance frequently exceeds job requirements. (নিজের দায়িত্বের চেয়েও ভালো কাজ করে।)"; break;
      case 5: comment = "Outstanding (অসাধারণ): Exceptional performance consistently exceeding job requirements. (অসাধারণ পারফরম্যান্স, যা সবসময় প্রত্যাশার চেয়ে অনেক বেশি।)"; break;
    }

    overallScoreRow = `
      <tr style="background-color: #f4f8fc;">
        <td style="border: 1px solid #ddd; padding: 4px 5px; font-size: 10px; font-weight: bold; color: #123B63; text-align: right;">Overall Score (মোট স্কোর)</td>
        <td style="border: 1px solid #ddd; padding: 4px 5px; font-size: 11px; font-weight: bold; color: #123B63; text-align: center;">${average.toFixed(2)}</td>
      </tr>
      <tr>
        <td colspan="2" style="border: 1px solid #ddd; padding: 4px 5px; font-size: 9px; color: #222; background-color: #fff; line-height: 1.2;">
          <strong>Rounded Score (রাউন্ডেড স্কোর):</strong> ${roundedAverage} &nbsp;|&nbsp;
          <strong>Comment:</strong> ${comment}
        </td>
      </tr>
    `;
  }

  let exceptionBlock = formData.exceptionalContribution ? `
    <div style="margin-bottom: 6px;">
      <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Exceptional Contribution (ব্যতিক্রমী অবদান)</h3>
      <p style="padding: 4px 6px; border: 1px solid #ccc; border-radius: 4px; font-size: 9px; line-height: 1.2; white-space: pre-wrap; background-color: #eaf6ea; margin: 0;">${formData.exceptionalContribution}</p>
    </div>` : '';

  let rowData = [
    new Date(),
    formData.empId, formData.empName, formData.empDesignation, formData.evalDesignation, formData.empDepartment,
    formData.evaluatorName, formData.eduDegree, formData.eduInstitution, formData.eduMajor,
    formData.eduYear, formData.eduResult,
    ...scoresOutput,
    scoreCount > 0 ? Number((totalScore / scoreCount).toFixed(2)) : "",
    formData.supervisorRemarks,
    formData.exceptionalContribution,
    docUrl,
    formData.supervisorEmail
  ];

  try {
    const regEmpRow = regFindEmpRow_(formData.empId);
    if (regEmpRow) {
      rowData.push(...regProcessSubmission_(formData, regEmpRow, formData.evaluatorName, formData.supervisorEmail));
    }
  } catch (err) { console.log("submission extras: " + err); }

  targetSheet.appendRow(rowData);

  const htmlTemplate = `
    <div style="font-family: Arial, sans-serif; padding: 5px 15px; color: #000; font-size: 9px; max-width: 800px; margin: auto;">

      <div style="text-align: center; border-bottom: 2px solid #123B63; padding-bottom: 4px; margin-bottom: 6px;">
        <h1 style="color: #123B63; margin: 0; font-size: 15px; font-weight: bold;">${orgName_()}</h1>
        <h2 style="margin: 2px 0; color: #000; font-size: 12px;">Performance Evaluation Form for Job Confirmation</h2>
        <h3 style="margin: 0; color: #444; font-weight: normal; font-size: 9px;">Service as of ${regGetSetting_("Effective_Date", "01-12-2026")}${isDemoMode_() ? " · DEMO DATA" : ""}</h3>
      </div>

      <div style="margin-bottom: 6px;">
        <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Employee Information (কর্মীর তথ্য)</h3>
        <table style="width: 100%; border-collapse: collapse; font-size: 9px;">
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 50%;"><strong>Employee ID:</strong> ${formData.empId}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 50%;"><strong>Employee Name:</strong> ${formData.empName}</td>
          </tr>
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Designation:</strong> ${formData.empDesignation}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Department:</strong> ${formData.empDepartment}</td>
          </tr>
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Joining Date:</strong> ${formData.empJoiningDate}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Job Tenure:</strong> ${formData.empTenure}</td>
          </tr>
        </table>
      </div>

      <div style="margin-bottom: 6px;">
        <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Highest Education Details (সর্বোচ্চ শিক্ষাগত যোগ্যতা)</h3>
        <table style="width: 100%; border-collapse: collapse; font-size: 9px;">
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 50%;"><strong>Degree:</strong> ${formData.eduDegree}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 50%;"><strong>Institution/Board:</strong> ${formData.eduInstitution}</td>
          </tr>
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Group/Major:</strong> ${formData.eduMajor}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Passing Year:</strong> ${formData.eduYear}</td>
          </tr>
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Result:</strong> ${formData.eduResult}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Education Level:</strong> ${formData.eduLevel || ""} (${formData.eduCompletion || ""})</td>
          </tr>
          <tr>
            <td colspan="2" style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Status:</strong> ${String(formData.eduUpdated) === "true" ? "Updated by supervisor" : (String(formData.eduConfirmed) === "true" ? "HR record – confirmed by supervisor" : "HR record")}</td>
          </tr>
        </table>
      </div>
      ${formData.isDriver ? `
      <div style="margin-bottom: 6px;">
        <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Driving Licence (ড্রাইভিং লাইসেন্স)</h3>
        <table style="width: 100%; border-collapse: collapse; font-size: 9px;">
          <tr>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 34%;"><strong>Category:</strong> ${formData.licenceCategory || ""}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 33%;"><strong>Issue Date:</strong> ${regFmtDate_(formData.licenceIssue)}</td>
            <td style="padding: 2px; border-bottom: 1px solid #eee; width: 33%;"><strong>Expiry Date:</strong> ${regFmtDate_(formData.licenceExpiry)}</td>
          </tr>
          <tr>
            <td colspan="3" style="padding: 2px; border-bottom: 1px solid #eee;"><strong>Status:</strong> ${String(formData.licConfirmed) === "true" ? "HR record – confirmed by supervisor" : "Entered / updated by supervisor"}</td>
          </tr>
        </table>
      </div>` : ""}

      <div style="margin-bottom: 6px;">
        <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Evaluation Scores (মূল্যায়ন স্কোর)</h3>
        <table style="width: 100%; border-collapse: collapse; margin-bottom: 0;">
          <thead>
            <tr style="background-color: #f0f0f0;">
              <th style="border: 1px solid #ddd; padding: 3px 5px; text-align: left; font-size: 9px; color: #000;">Criteria</th>
              <th style="border: 1px solid #ddd; padding: 3px 5px; text-align: center; width: 60px; font-size: 9px; color: #000;">Score (1-5)</th>
            </tr>
          </thead>
          <tbody>
            ${pdfCriteriaRows}
            ${overallScoreRow}
          </tbody>
        </table>
      </div>

      ${exceptionBlock}

      <div style="margin-bottom: 6px;">
        <h3 style="color: #123B63; font-size: 10px; border-bottom: 1px solid #ccc; padding-bottom: 2px; margin-bottom: 3px; margin-top:0;">Supervisor Remarks (সুপারভাইজারের মন্তব্য)</h3>
        <p style="padding: 4px 6px; border: 1px solid #ccc; border-radius: 4px; font-size: 9px; line-height: 1.2; white-space: pre-wrap; background-color: #fcfcfc; margin: 0;">${formData.supervisorRemarks}</p>
      </div>

      <table style="width: 100%; margin-top: 25px; text-align: center; font-size: 10px; border: none; font-weight: bold;">
        <tr>
          <td style="border: none; width: 33%;">
            <br>
            <strong>${formData.evaluatorName}</strong><br>
            <span style="border-top: 1px solid #000; padding-top: 3px; display: inline-block; width: 80%;">Supervisor</span>
          </td>
          <td style="border: none; width: 33%;">
            <br><br>
            <span style="border-top: 1px solid #000; padding-top: 3px; display: inline-block; width: 80%;">HR Manager</span>
          </td>
          <td style="border: none; width: 33%;">
            <br><br>
            <span style="border-top: 1px solid #000; padding-top: 3px; display: inline-block; width: 80%;">Approving Authority</span>
          </td>
        </tr>
      </table>

      <p style="font-style: italic; color: #666; font-size: 8px; text-align: center; margin-top: 10px;">This file is digitally generated, no physical signature of the supervisor is required.</p>
    </div>
  `;

  const blob = HtmlService.createHtmlOutput(htmlTemplate).getAs('application/pdf').setName(`Evaluation_${formData.empId}_${formData.empName}.pdf`);

  try {
    const folder = reportsFolder_();
    folder.createFile(blob);
  } catch(e) {
    return { success: false, message: "Drive Access Error: " + e.message + " -> Please run 'setupPermissions' in the code editor." };
  }

  const emailBody = `Dear sir/ma'am,

Greetings from the HR Team.

Thank you for evaluating the performance of ${formData.empName}, ${formData.empDesignation} (ID: ${formData.empId}). We have received the evaluation perfectly.

Thank you for your cooperation.

Regards,
HR Team`;

  try {
    // Demo mode: fictional supervisor addresses, so the copy goes to the system owner
    const recipient = isDemoMode_() ? Session.getEffectiveUser().getEmail() : formData.supervisorEmail;
    GmailApp.sendEmail(
      recipient,
      `Performance Evaluation Copy - ${formData.empName} (${formData.empId})${isDemoMode_() ? " [DEMO]" : ""}`,
      emailBody,
      { attachments: [blob] }
    );
  } catch (e) {
    return { success: false, message: "Email Error: " + e.message };
  }

  return { success: true, message: "Success" };
}

// =====================================================================
// EXTRAS: education history, driver licence, eligibility
// Sheets used: "Education History", "Licence History", "Settings",
// Employee Data col W = "Min Education Required (Override)"
// =====================================================================
function regGetSetting_(key, fallback) {
  const sh = getSS_().getSheetByName("Settings");
  if (!sh) return fallback;
  const v = sh.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() === key) return String(v[i][1]).trim();
  }
  return fallback;
}

function regParseDate_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === "[object Date]") return isNaN(v) ? null : v;
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}

function regFmtDate_(v) {
  const d = regParseDate_(v);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), "dd-MM-yyyy") : String(v || "");
}

function regEduRank_(level) {
  const s = String(level || "").toLowerCase();
  if (!s) return -1;
  if (s.indexOf("below") > -1 || s.indexOf("class") > -1 || s.indexOf("jsc") > -1 || s.indexOf("psc") > -1) return 0;
  if (s.indexOf("master") > -1 || s.indexOf("kamil") > -1) return 5;
  if (s.indexOf("bachelor") > -1 || s.indexOf("fazil") > -1 || s.indexOf("honours") > -1) return 4;
  if (s.indexOf("diploma") > -1) return 3;
  if (s.indexOf("hsc") > -1 || s.indexOf("alim") > -1) return 2;
  if (s.indexOf("ssc") > -1 || s.indexOf("dakhil") > -1) return 1;
  return 0;
}

function regLatestRow_(sheetName, empId) {
  const sh = getSS_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][1]).trim() === String(empId).trim()) return v[i];
  }
  return null;
}

function regGetEducation_(empId) {
  const r = regLatestRow_("Education History", empId);
  if (!r) return null;
  return { level: r[3], degree: r[4], institution: r[5], group: r[6], year: String(r[7]),
           result: r[8], completion: r[9], source: r[10] };
}

function regGetLicence_(empId) {
  const r = regLatestRow_("Licence History", empId);
  if (!r) return null;
  return { category: r[3], issueDate: regFmtDate_(r[4]), expiryDate: regFmtDate_(r[5]), source: r[7] };
}

function regIsDriver_(designation) {
  return /driver/i.test(String(designation || ""));
}

// edu / lic: objects as above (may be null). minOverride: Employee Data col W.
function regEligibility_(designation, minOverride, edu, lic) {
  const isDriver = regIsDriver_(designation);
  const effStr = regGetSetting_("Effective_Date", "01-12-2026");
  const eff = regParseDate_(effStr) || new Date(2026, 11, 1);
  const notMet = [], pending = [];

  const applyEdu = !isDriver || regGetSetting_("HSC_Rule_Applies_To_Drivers", "No").toLowerCase() === "yes";
  if (applyEdu) {
    const req = String(minOverride || "").trim() || regGetSetting_("Min_Education_Default", "HSC");
    const reqRank = regEduRank_(req);
    if (!edu || !edu.level) {
      pending.push("Education information not available");
    } else if (regEduRank_(edu.level) < reqRank) {
      notMet.push("Education below required level (required: " + req + " or above; found: " + edu.level + ")");
    } else if (String(edu.completion || "").toLowerCase().indexOf("complete") !== 0) {
      notMet.push("Required education (" + req + ") not completed (status: " + (edu.completion || "not stated") + ")");
    }
  }

  if (isDriver && regGetSetting_("Driver_Valid_Licence_Required", "Yes").toLowerCase() === "yes") {
    const exp = lic ? regParseDate_(lic.expiryDate) : null;
    if (!lic || !exp) {
      pending.push("Driving licence information not available");
    } else if (exp < eff) {
      notMet.push("Driving licence not valid on " + effStr + " (expiry: " + regFmtDate_(exp) + ")");
    }
  }

  let status = "Eligible";
  if (notMet.length) status = "Not Eligible";
  else if (pending.length) status = "Pending Information";
  return { status: status, reason: notMet.concat(pending).join("; "), isDriver: isDriver,
           licenceValid: isDriver ? (lic && regParseDate_(lic.expiryDate) ? (regParseDate_(lic.expiryDate) >= eff ? "Yes" : "No") : "Unknown") : "N/A" };
}

// Extra fields returned with getEmployee
function regEmployeeExtras_(empRow) {
  const empId = String(empRow[0]).trim();
  const edu = regGetEducation_(empId);
  const lic = regGetLicence_(empId);
  return {
    education: edu,               // null => form stays blank
    isDriver: regIsDriver_(empRow[2]),
    licence: lic,
    effectiveDate: regGetSetting_("Effective_Date", "01-12-2026")
  };
}

// Called on submit. Saves history rows (never overwrites) and returns
// the extra columns AJ:AS for the Evaluation Data row.
function regFindEmpRow_(empId) {
  const v = getSS_().getSheetByName("Employee Data").getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).trim() === String(empId).trim()) return v[i];
  return null;
}

function regProcessSubmission_(data, empRow, evaluatorName, evaluatorEmail) {
  const ss = getSS_();
  const empId = String(empRow[0]).trim();
  const name = empRow[1];
  const designation = empRow[2];
  const minOverride = empRow[22] || "";
  const now = new Date();
  const who = (evaluatorName || "") + (evaluatorEmail ? " <" + evaluatorEmail + ">" : "");

  let edu = regGetEducation_(empId);
  const submittedEdu = {
    level: data.eduLevel || "", degree: data.eduDegree || "", institution: data.eduInstitution || "",
    group: data.eduMajor || "", year: data.eduYear || "", result: data.eduResult || "",
    completion: data.eduCompletion || ""
  };
  const eduUpdated = String(data.eduUpdated) === "true" || !edu;
  if (eduUpdated && (submittedEdu.level || submittedEdu.degree)) {
    ss.getSheetByName("Education History").appendRow([
      now, "'" + empId, name, submittedEdu.level, submittedEdu.degree, submittedEdu.institution,
      submittedEdu.group, "'" + submittedEdu.year, submittedEdu.result, submittedEdu.completion,
      edu ? "Supervisor update via evaluation portal" : "Supervisor entry via evaluation portal (no previous record)",
      who, edu ? "Previous record kept above" : ""
    ]);
    edu = submittedEdu;
    edu.source = "Updated by supervisor";
  } else if (edu) {
    edu.source = String(data.eduConfirmed) === "true" ? "HR record – confirmed by supervisor" : "HR record (not confirmed)";
  }

  let lic = regGetLicence_(empId);
  if (regIsDriver_(designation) && (data.licenceCategory || data.licenceExpiry)) {
    const sub = { category: data.licenceCategory || "", issueDate: regFmtDate_(data.licenceIssue),
                  expiryDate: regFmtDate_(data.licenceExpiry) };
    const changed = !lic || lic.category !== sub.category || lic.issueDate !== sub.issueDate || lic.expiryDate !== sub.expiryDate;
    if (changed) {
      const tmp = regEligibility_(designation, minOverride, edu, sub);
      ss.getSheetByName("Licence History").appendRow([
        now, "'" + empId, name, sub.category, sub.issueDate, sub.expiryDate, tmp.licenceValid,
        lic ? "Supervisor update via evaluation portal" : "Supervisor entry via evaluation portal", who
      ]);
    }
    lic = sub;
  }

  const el = regEligibility_(designation, minOverride, edu, lic);
  return [
    edu ? edu.level : "", edu ? edu.completion : "", eduUpdated ? "Yes" : "No",
    lic ? lic.category : (el.isDriver ? "" : "N/A"),
    lic ? lic.issueDate : (el.isDriver ? "" : "N/A"),
    lic ? lic.expiryDate : (el.isDriver ? "" : "N/A"),
    el.licenceValid, el.status, el.reason, edu ? (edu.source || "") : ""
  ];
}

/**
 * HR-approved eligibility exceptions. Reads Settings key "Eligibility_Exception_IDs"
 * (comma-separated Employee IDs). Listed IDs skip the category and minimum-tenure checks.
 */
function regEligibilityExceptions_() {
  const sheet = getSS_().getSheetByName("Settings");
  if (!sheet) return [];
  const data = sheet.getDataRange().getDisplayValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === "Eligibility_Exception_IDs") {
      return String(data[i][1]).split(/[,\s]+/).map(s => s.trim()).filter(Boolean);
    }
  }
  return [];
}


// =====================================================================
// DEMO SETUP — builds every tab and loads fictional demo data
// =====================================================================
const DEMO_EMP_HEADERS = ["Employee ID", "Employee Name", "Designation", "Department", "Division", "Category", "Type",
  "Joining Date", "Expire Date", "Supervisor", "Evaluated As (Override)", "Phone", "Mail", "Gender", "Date Of Birth",
  "Resign Date", "Religion", "Blood Group", "Company", "Supervisor Phone", "Supervisor Mail", "Status",
  "Min Education Required (Override)"];

const DEMO_EVAL_EXTRA_HEADERS = ["Education Level", "Completion Status", "Education Updated by Supervisor",
  "Licence Category", "Licence Issue Date", "Licence Expiry Date", "Licence Valid on Effective Date",
  "Confirmation Eligibility", "Eligibility Reason", "Education Source"];

const DEMO_SUPERVISORS = [
  ["20001", "Ayesha Rahman", "Operations Manager", "Operations", "ayesha.rahman@example.com"],
  ["20002", "Daniel Brooks", "Facilities Manager", "Facilities", "daniel.brooks@example.com"],
  ["20003", "Farhan Kabir", "IT Manager", "Information Technology", "farhan.kabir@example.com"],
  ["20004", "Michael Chen", "Transport Coordinator", "Transport", "michael.chen@example.com"],
  ["20005", "Priya Sen", "Administration Manager", "Administration", "priya.sen@example.com"]
];

// [ID, Name, Designation, Department, Category, Joining Date, Supervisor ID]
const DEMO_EMPLOYEES = [
  ["10001", "Arif Hossain", "Office Assistant", "Administration", "Probation", "05-01-2025", "20005"],
  ["10002", "Sadia Islam", "Administrative Assistant", "Administration", "Probation", "16-03-2025", "20005"],
  ["10003", "Rahim Uddin", "Driver", "Transport", "Probation", "01-02-2025", "20004"],
  ["10004", "Kamal Ahmed", "Driver", "Transport", "Probation", "10-06-2025", "20004"],
  ["10005", "Tanvir Hasan", "IT Staff", "Information Technology", "Probation", "02-09-2024", "20003"],
  ["10006", "Nadia Chowdhury", "IT Assistant", "Information Technology", "Probation", "15-12-2024", "20003"],
  ["10007", "Jamal Mia", "Electrician", "Facilities", "Probation", "20-04-2025", "20002"],
  ["10008", "Rubel Sarkar", "Plumber", "Facilities", "Probation", "11-11-2024", "20002"],
  ["10009", "Sumon Das", "Security Guard", "Facilities", "Probation", "01-01-2025", "20002"],
  ["10010", "Mitu Akter", "Office Staff", "Operations", "Probation", "07-07-2024", "20001"],
  ["10011", "Shakil Ahmed", "Technician", "Operations", "Probation", "23-02-2025", "20001"],
  ["10012", "Rina Begum", "Nurse", "Operations", "Probation", "03-03-2025", "20001"],
  ["10013", "Habib Khan", "Lift Operator", "Facilities", "Probation", "18-08-2024", "20002"],
  ["10014", "Lima Roy", "Records Assistant", "Administration", "Permanent", "01-05-2019", "20005"],
  ["10015", "Fahim Reza", "Support Staff", "Operations", "Probation", "01-10-2026", "20001"],
  ["10016", "Selim Hossain", "Lift Operator", "Facilities", "Part-time", "01-02-2026", "20002"]
];

// [ID, Level, Degree, Institution/Board, Group/Major, Year, Result, Completion]
const DEMO_EDUCATION = [
  ["10001", "HSC / Alim / Equivalent", "HSC", "Dhaka Board", "Humanities", "2019", "GPA 4.25", "Completed"],
  ["10002", "Bachelor / Fazil / Equivalent", "BBA", "National University", "Management", "2022", "CGPA 3.10", "Completed"],
  ["10005", "Diploma (after SSC)", "Diploma in Computer Technology", "Technical Education Board", "Computer", "2021", "CGPA 3.45", "Completed"],
  ["10007", "SSC / Dakhil / Equivalent", "SSC", "Cumilla Board", "Science", "2016", "GPA 3.80", "Completed"],
  ["10010", "HSC / Alim / Equivalent", "HSC", "Rajshahi Board", "Business Studies", "2020", "GPA 4.00", "Completed"],
  ["10012", "Diploma (after SSC)", "Diploma in Nursing", "Nursing & Midwifery Council", "Nursing", "2023", "Passed", "Completed"]
];

// [ID, Category, Issue Date, Expiry Date]
const DEMO_LICENCES = [
  ["10003", "Heavy", "15-03-2021", "14-03-2031"],
  ["10004", "Light", "10-01-2020", "09-01-2026"]
];

function setupDemo() {
  const ss = getSS_();
  if (/^Untitled/i.test(ss.getName())) ss.rename("Employee Performance Evaluation System (Demo)");
  initializeSystem(); // Evaluation Data headers + Criteria Database

  const sheet_ = (name, headers) => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#e3f2fd");
    sh.setFrozenRows(1);
    return sh;
  };

  // Evaluation Data: add the extra columns written on submission
  const ev = ss.getSheetByName("Evaluation Data");
  ev.getRange(1, 36, 1, DEMO_EVAL_EXTRA_HEADERS.length).setValues([DEMO_EVAL_EXTRA_HEADERS])
    .setFontWeight("bold").setBackground("#e3f2fd");
  ev.setFrozenRows(1);

  // Supervisor Directory
  const sd = sheet_("Supervisor Directory", ["Supervisor ID", "Name", "Designation", "Department", "Official Email"]);
  sd.getRange(2, 1, DEMO_SUPERVISORS.length, 5).setNumberFormat("@").setValues(DEMO_SUPERVISORS);

  // Employee Data
  const sup = {}; DEMO_SUPERVISORS.forEach(s => sup[s[0]] = s);
  const rows = DEMO_EMPLOYEES.map(e => {
    const s = sup[e[6]];
    return [e[0], e[1], e[2], e[3], "Main Office", e[4], "Staff", e[5], "-", s[1] + " (" + s[0] + ")", "",
            "-", "-", "-", "-", "-", "-", "-", orgName_(), "-", s[4], "Active", ""];
  });
  const ed = sheet_("Employee Data", DEMO_EMP_HEADERS);
  ed.getRange(2, 1, rows.length, DEMO_EMP_HEADERS.length).setNumberFormat("@").setValues(rows);

  // Education History and Licence History (initial HR records)
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
  const nameOf = {}; DEMO_EMPLOYEES.forEach(e => nameOf[e[0]] = e[1]);
  const eh = sheet_("Education History", ["Timestamp", "Employee ID", "Employee Name", "Education Level", "Degree Name",
    "Institution/Board", "Group/Major", "Passing Year", "Result", "Completion Status", "Source", "Entered By", "Note"]);
  const eduRows = DEMO_EDUCATION.map(d => [today, d[0], nameOf[d[0]], d[1], d[2], d[3], d[4], d[5], d[6], d[7], "HR records", "HR (initial data)", ""]);
  eh.getRange(2, 1, eduRows.length, 13).setNumberFormat("@").setValues(eduRows);

  const lh = sheet_("Licence History", ["Timestamp", "Employee ID", "Employee Name", "Licence Category", "Issue Date",
    "Expiry Date", "Valid on Effective Date", "Source", "Entered By"]);
  const licRows = DEMO_LICENCES.map(l => [today, l[0], nameOf[l[0]], l[1], l[2], l[3], "", "HR records", "HR (initial data)"]);
  lh.getRange(2, 1, licRows.length, 9).setNumberFormat("@").setValues(licRows);

  // Settings
  const st = sheet_("Settings", ["Key", "Value", "Description"]);
  const settings = [
    ["Organization_Name", "Demo Company Ltd.", "Shown on the PDF report"],
    ["Effective_Date", "01-12-2026", "Tenure is calculated as of this date (DD-MM-YYYY)"],
    ["Min_Tenure_Months", "10", "Minimum months of service on the effective date"],
    ["Eligible_Categories", "Probation", "Comma-separated employee categories that can be evaluated"],
    ["Eligibility_Exception_IDs", "10016", "HR-approved IDs that skip the category and tenure checks"],
    ["Min_Education_Default", "HSC", "Minimum education for confirmation"],
    ["HSC_Rule_Applies_To_Drivers", "No", "Apply the education rule to drivers?"],
    ["Driver_Valid_Licence_Required", "Yes", "Drivers need a licence valid on the effective date"],
    ["Demo_Mode", "Yes", "Yes = OTP shown on screen and PDF copy emailed to the owner"],
    ["Instruction_Bengali", "Search the employee by ID, verify details, rate each criterion, verify your ID and OTP, then submit.", "Instruction text"]
  ];
  st.getRange(2, 1, settings.length, 3).setNumberFormat("@").setValues(settings);
  st.autoResizeColumns(1, 3);

  // Tab order
  ["Employee Data", "Supervisor Directory", "Evaluation Data", "Education History", "Licence History", "Criteria Database", "Settings"]
    .forEach((n, i) => { const sh = ss.getSheetByName(n); ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); });
  const s1 = ss.getSheetByName("Sheet1"); if (s1 && ss.getSheets().length > 7) ss.deleteSheet(s1);
  ss.setActiveSheet(ss.getSheetByName("Employee Data"));
  return "Demo ready: " + DEMO_EMPLOYEES.length + " employees, " + DEMO_SUPERVISORS.length + " supervisors.";
}

// Clears submitted evaluations and supervisor-entered history so the public demo can be tried again
function resetDemo() {
  if (!isDemoMode_()) throw new Error("resetDemo only runs when Settings > Demo_Mode is Yes.");
  const ss = getSS_();
  const ev = ss.getSheetByName("Evaluation Data");
  if (ev.getLastRow() > 1) ev.getRange(2, 1, ev.getLastRow() - 1, ev.getLastColumn()).clearContent();
  ["Education History", "Licence History"].forEach(n => {
    const sh = ss.getSheetByName(n);
    const v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][11] || v[i][8] || "").indexOf("HR (initial data)") === -1) sh.deleteRow(i + 1);
  });
  return "Demo reset.";
}

// Optional: reset the public demo every night at about 2 AM
function installDailyReset() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "resetDemo").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("resetDemo").timeBased().everyDays(1).atHour(2).create();
  return "Daily reset installed.";
}
