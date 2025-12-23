/*************************************************
* * CONSTANTS & HELPERS
*************************************************/
const TIME_ZONE = "Asia/Kolkata";
const MEMBERS_SHEET = "MEMBERS";
const MEMBER_MAX = 15;
const MEMBER_LEDGER_HEADERS = [
"Date",          // A
"Type",          // B
"Description",   // C
"Principal Δ",   // D
"Interest Δ",    // E
"Principal Bal", // F
"Interest Bal"   // G
];
function doGet() {
return HtmlService.createHtmlOutputFromFile("index")
.setTitle("Loan Dashboard")
.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}






function _ensureMembersSheet() {
const ss = SpreadsheetApp.getActive();
let sh = ss.getSheetByName(MEMBERS_SHEET);
if (!sh) {
sh = ss.insertSheet(MEMBERS_SHEET);
sh.getRange(1, 1, 1, 2).setValues([["ID", "Name"]]);
}
return sh;
}


//Adding sheet in the name of members


function _ensureMemberLedger(memberName) {
const ss = SpreadsheetApp.getActive();
let sh = ss.getSheetByName(memberName);
if (!sh) {
sh = ss.insertSheet(memberName);
sh.getRange(1, 1, 1, MEMBER_LEDGER_HEADERS.length)
.setValues([MEMBER_LEDGER_HEADERS]);
} else {
const hdr = sh.getRange(1, 1, 1, MEMBER_LEDGER_HEADERS.length).getValues()[0];
if (!hdr[0]) {
sh.getRange(1, 1, 1, MEMBER_LEDGER_HEADERS.length)
.setValues([MEMBER_LEDGER_HEADERS]);
}
}
return sh;
}


function _fmtDateDisplay(d) {
 if (!(d instanceof Date)) d = new Date(d);
 return Utilities.formatDate(d, TIME_ZONE, "dd/MM/yyyy");
}


function _fmtDateISO(d) {
if (!(d instanceof Date)) d = new Date(d);
return Utilities.formatDate(d, TIME_ZONE, "yyyy-MM-dd");
}


function _parseISO(iso) {
if (iso instanceof Date) return iso;
const p = String(iso).split("-").map(Number);
return new Date(p[0], p[1] - 1, p[2]);
}
function _daysBetween(d1, d2) {
const ms = _parseISO(d2).getTime() - _parseISO(d1).getTime();
return Math.floor(ms / (1000 * 60 * 60 * 24));
}
/*************************************************
* MEMBER MANAGEMENT
*************************************************/
function getMembers() {
const sh = _ensureMembersSheet();
const last = sh.getLastRow();
if (last < 2) return [];
const vals = sh.getRange(2, 1, last - 1, 2).getValues();
return vals.map(r => ({ id: r[0], name: r[1] })).filter(m => m.name);
}








function addMember(name) {
name = String(name || "").trim();
if (!name) return { success: false, message: "Name is required." };
const members = getMembers();
if (members.length >= MEMBER_MAX) {
return { success: false, message: "Maximum members reached (" + MEMBER_MAX + ")." };
}
if (members.some(m => m.name === name)) {
return { success: false, message: "Member already exists." };
}
const sh = _ensureMembersSheet();
const newId = members.length ? Math.max(...members.map(m => m.id)) + 1 : 1;
sh.appendRow([newId, name]);
_ensureMemberLedger(name);
return { success: true, message: "Member added.", members: getMembers() };
}








function editMember(oldName, newName) {
oldName = String(oldName || "").trim();
newName = String(newName || "").trim();
if (!oldName || !newName)
return { success: false, message: "Both names required." };
const sh = _ensureMembersSheet();
const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
let row = null;
vals.forEach((r, i) => { if (r[1] === oldName) row = i + 2; });
if (!row) return { success: false, message: "Member not found." };
sh.getRange(row, 2).setValue(newName);
const ss = SpreadsheetApp.getActive();
const ledgerSh = ss.getSheetByName(oldName);
if (ledgerSh) ledgerSh.setName(newName);
return { success: true, message: "Member updated.", members: getMembers() };
}
function deleteMember(name) {
name = String(name || "").trim();
if (!name) return { success: false, message: "Name required." };
const sh = _ensureMembersSheet();
const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
let row = null;
vals.forEach((r, i) => { if (r[1] === name) row = i + 2; });
if (!row) return { success: false, message: "Member not found." };
sh.deleteRow(row);
const ss = SpreadsheetApp.getActive();
const ledger = ss.getSheetByName(name);
if (ledger) ss.deleteSheet(ledger);
return { success: true, message: "Member deleted.", members: getMembers() };
}
/*************************************************
* MEMBER STATE + INTEREST ENGINE
*************************************************/
function _getMemberState(name) {
const sh = _ensureMemberLedger(name);
const last = sh.getLastRow();
if (last < 2) {
return { principalBal: 0, interestBal: 0, lastDate: null };
}
const r = sh.getRange(last, 1, 1, MEMBER_LEDGER_HEADERS.length).getValues()[0];
return {
principalBal: Number(r[5]) || 0,
interestBal: Number(r[6]) || 0,
lastDate: r[0] ? _fmtDateISO(r[0]) : null
};
}




function _accrueInterest(name, toISO, annualRatePercent) {
const sh = _ensureMemberLedger(name);
const state = _getMemberState(name);
if (!state.lastDate || state.principalBal <= 0) return state;
const from = _parseISO(state.lastDate);
const to = _parseISO(toISO);
const days = _daysBetween(from, to);
if (days <= 0) return state;
const ratePerDay = (annualRatePercent / 100) / 365;
const accrued = applyRounding(state.principalBal * ratePerDay * days);
const newInterest = applyRounding(state.interestBal + accrued);
sh.appendRow([
to,
"INTEREST",
`${days} days interest`,
0,
accrued,
state.principalBal,
newInterest
]);
return {
principalBal: state.principalBal,
interestBal: newInterest,
lastDate: _fmtDateISO(to)
};
}
/*************************************************
* LOAN ENGINE – RECORD TRANSACTION
*************************************************/




function recordMemberTransaction(p) {
 const name = (p.memberName || "").trim();
 if (!name) return { success: false, message: "Select a member." };


 const dateISO = _fmtDateISO(p.dateISO || new Date());
 const type = p.type === "REPAYMENT" ? "REPAYMENT" : "LOAN";
 const amount = Number(p.amount) || 0;
 const rate = Number(p.annualRatePercent) || 12;


 if (amount <= 0)
   return { success: false, message: "Amount must be > 0." };


 const sh = _ensureMemberLedger(name);


 // ❗ Prevent inserting older dates (keep oldest→newest)
 const stateBefore = _getMemberState(name);
 if (stateBefore.lastDate && dateISO < stateBefore.lastDate) {
   return {
     success: false,
     message: "Cannot insert earlier date. Last entry is dated " + stateBefore.lastDate
   };
 }


 // Accrue interest up to this transaction date
 let state = _accrueInterest(name, dateISO, rate);
 let principal = Number(state.principalBal) || 0;
 let interest = Number(state.interestBal) || 0;


 if (type === "LOAN") {
   principal = applyRounding(principal + amount);


   sh.appendRow([
     _parseISO(dateISO),
     "LOAN",
     "Loan disbursed",
     amount,
     0,
     principal,
     interest
   ]);


 } else {
    let remaining = amount;


const interestPaid = applyRounding(Math.min(interest, remaining));
interest = applyRounding(interest - interestPaid);
remaining = applyRounding(remaining - interestPaid);


let principalPaid = 0;
if (remaining > 0) {
 principalPaid = applyRounding(Math.min(principal, remaining));
 principal = applyRounding(principal - principalPaid);
 remaining = applyRounding(remaining - principalPaid);
}


   sh.appendRow([
     _parseISO(dateISO),
     "REPAYMENT",
     "Repayment",
     -principalPaid,
     -interestPaid,
     principal,
     interest
   ]);
 }


 return {
   success: true,
   message: "Transaction saved.",
   memberSummary: getMemberSummary(name),
   mainSummary: getMainLoanSummary(),
   ledger: getMemberLedger(name)  // oldest→newest
 };
}




/*************************************************
* SUMMARY + LEDGER UTILITIES
*************************************************/




function getMemberLedger(name) {
const sh = _ensureMemberLedger(name);
const last = sh.getLastRow();
if (last < 2) return [];
const rows = sh.getRange(2, 1, last - 1, MEMBER_LEDGER_HEADERS.length).getValues();
return rows.map(r => ({
date: r[0] ? _fmtDateDisplay(r[0]) : "",
type: r[1],
desc: r[2],
principalDelta: Number(r[3]) || 0,
interestDelta: Number(r[4]) || 0,
principalBal: Number(r[5]) || 0,
interestBal: Number(r[6]) || 0
}));


}






function getMemberSummary(name) {
const sh = _ensureMemberLedger(name);
const last = sh.getLastRow();
if (last < 2) {
return {
memberName: name,
principalBal: 0,
interestBal: 0,
totalOutstanding: 0,
lastDate: null
};
}
const r = sh.getRange(last, 1, 1, MEMBER_LEDGER_HEADERS.length).getValues()[0];
/*const p = Number(r[5]) || 0;
const i = Number(r[6]) || 0;*/
const p = applyRounding(Number(r[5]) || 0);
const i = applyRounding(Number(r[6]) || 0);
return {
memberName: name,
principalBal: p,
interestBal: i,
totalOutstanding: p + i,
lastDate: r[0] ? _fmtDateISO(r[0]) : null
};
}
/*************************************************
* DASHBOARD SUMMARY
*************************************************/
function getMainLoanSummary() {
const members = getMembers();
let totalP = 0, totalI = 0;
members.forEach(m => {
const s = getMemberSummary(m.name);
/*totalP += s.principalBal;
totalI += s.interestBal;*/
totalP = applyRounding(totalP + s.principalBal);
totalI = applyRounding(totalI + s.interestBal);
});
const outstanding =applyRounding(totalP + totalI);
const months = 12;
const suggestedEmi = months > 0 ? Math.ceil(outstanding / months) : 0;
return {
totalPrincipal: totalP,
totalInterest: totalI,
totalOutstanding: outstanding,
defaultEmiMonths: months,
suggestedEmi
};
}
/*************************************************
* REPORTS + MEMBER LOAN STATS
*************************************************/
function getReportsData() {
const ss = SpreadsheetApp.getActive();
const members = getMembers();
const memberNames = [];
const outstandingList = [];
let topPName = "-", topIName = "-";
let maxP = 0, maxI = 0;
members.forEach(m => {
const sh = ss.getSheetByName(m.name);
if (!sh) return;
const last = sh.getLastRow();
if (last <= 1) return;
const rows = sh.getRange(2, 1, last - 1, 7).getValues();
const r = rows[rows.length - 1];
const p = Number(r[5]) || 0;
const i = Number(r[6]) || 0;
memberNames.push(m.name);
outstandingList.push(p + i);
if (p > maxP) { maxP = p; topPName = m.name; }
if (i > maxI) { maxI = i; topIName = m.name; }
});
return {
totalMembers: members.length,
topPrincipalBorrower: topPName,
topInterestBorrower: topIName,
memberNames,
outstandingList
};
}








function getMemberLoanStats() {
const ss = SpreadsheetApp.getActive();
const members = getMembers();
return members.map(m => {
const sh = ss.getSheetByName(m.name);
if (!sh) return { name: m.name, principal: 0, interest: 0, totalOutstanding: 0 };
const last = sh.getLastRow();
if (last <= 1)
return { name: m.name, principal: 0, interest: 0, totalOutstanding: 0 };
const rows = sh.getRange(2, 1, last - 1, 7).getValues();
const r = rows[rows.length - 1];
return {
name: m.name,
principal: Number(r[5]) || 0,
interest: Number(r[6]) || 0,
totalOutstanding: (Number(r[5]) || 0) + (Number(r[6]) || 0)
};
});
}






/*************************************************
* SETTINGS
*************************************************/
function saveDashboardSettings(s) {
PropertiesService.getScriptProperties().setProperties(s);
return { success: true };
}
/*************************************************
* INITIAL STATE FOR UI
*************************************************/
/* commented for speeding up initial load
and added below improve version
function getInitialState(){
 const settings = PropertiesService.getScriptProperties().getProperties();


 return {
   members: getMembers(),
   mainSummary: getMainLoanSummary(),
   reportsData: getReportsData(),
   memberLoanStats: getMemberLoanStats(),
   settings: settings     // NEW
 };
}*/
//added new function for Speed up
function getStartupData(){
 return {
   members: getMembers(),
   mainSummary: getMainLoanSummary(),
   settings: PropertiesService.getScriptProperties().getProperties()
 };
}




/*************************************************
* MEMBER DETAILS (USED BY HTML on member change)
*************************************************/
function getMemberDetails(name){
 name = String(name || "").trim();


 if (!name) {
   return {
     summary: null,
     ledger: []
   };
 }


 return {
   summary: getMemberSummary(name),
   ledger: getMemberLedger(name)
 };
}




function applyRounding(value){
 const settings = PropertiesService.getScriptProperties().getProperties();
 const mode = settings.rounding || "HALF";


 if(mode === "UP")      return Math.ceil(value);
 if(mode === "DOWN")    return Math.floor(value);
 return Math.round(value); // HALF
}


function getAccruedInterest(name, toISO){
 const state = _getMemberState(name);


 if (!state.lastDate || state.principalBal <= 0)
   return 0;


 const from = _parseISO(state.lastDate);
 const to = _parseISO(toISO);


 const days = _daysBetween(from, to);
 if (days <= 0) return 0;


 const ratePerDay = (12 / 100) / 365; // default 12% per year
 const accrued = state.principalBal * ratePerDay * days;


 //return accrued;
 return applyRounding(accrued);
}




//Delete FUNCTION STARTS


function deleteLastLedgerEntry(member) {


 member = String(member || "").trim();
 if (!member) {
   return { success: false, message: "Member required." };
 }


 const sh = _ensureMemberLedger(member);
 const last = sh.getLastRow();


 if (last <= 1) {
   return { success: false, message: "No entries to delete." };
 }


 sh.deleteRow(last);


 return {
   success: true,
   message: "Last entry deleted.",
   ledger: getMemberLedger(member),
   summary: getMemberSummary(member),
   mainSummary: getMainLoanSummary()
 };
}








/*************************************************
* SMS (stub, expandable to real API)
*************************************************/
/*function sendSmsAlertStub(memberName, message) {
Logger.log("SMS to " + memberName + ": " + message);
return { success: true, message: "SMS stub executed." };
}*/


function sendSms(mobile, message) {
 mobile = String(mobile || "").trim();
 message = String(message || "").trim();


 if (!mobile || !message) {
   return { success: false, message: "Mobile and message required." };
 }


 // 🔹 STUB (for now)
 Logger.log("SMS TO: " + mobile);
 Logger.log("MESSAGE: " + message);


 // ✅ Always return success for stub
 return {
   success: true,
   message: "SMS sent (stub)"
 };
}


function getSystemPin(){
 const props = PropertiesService.getScriptProperties();
 return props.getProperty("SYSTEM_PIN") || "4567";
}


function setSystemPin(newPin){
 newPin = String(newPin || "").trim();


 if (!/^\d{4}$/.test(newPin)) {
   return { success: false, message: "PIN must be 4 digits." };
 }


 PropertiesService.getScriptProperties()
   .setProperty("SYSTEM_PIN", newPin);


 return { success: true, message: "PIN updated successfully." };
}







