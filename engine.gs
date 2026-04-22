/**
 * Created by Jann Ted lagarde
 * Core Engine Stable Version
 **/

const SHEET_ID = '1iOBknA8NxonqrgavvP7VGNvMuqdz8NGutABz5_tpWkc';
const SUPER_USER_LDAP = 'supuser';
const SUPER_USER_HASH = '1d18f504423b49982424bc01f8090fb4987514aeb1f649bf328baab5f4625d99';

function hashPassword(password) {
  const signature = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password));
  return signature.map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

function getSheet(tabName) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheetByName(tabName);
}

function getSheetData(tabName) {
  const sheet = getSheet(tabName);
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  if (data.length < 1) return { headers: [], rows: [] };
  return { headers: data[0], rows: data.slice(1) };
}

function logToSheet(actor, action, details) {
  try {
    const sheet = getSheet('Logs');
    if (sheet) {
      sheet.appendRow([new Date(), actor, action, details]);
      if (sheet.getLastRow() > 10000) {
        sheet.deleteRows(2, 1000);
      }
    }
  } catch (e) {
    console.error("Logging failed: " + e.message);
  }
}

function getSheetLogs() {
  const sheet = getSheet('Logs');
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return []; 
  const startRow = Math.max(2, lastRow - 19);
  const numRows = lastRow - startRow + 1;
  const data = sheet.getRange(startRow, 1, numRows, 4).getValues();
  return data.reverse().map(row => ({
    time: Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), 'MM/dd HH:mm'),
    actor: row[1],
    action: row[2],
    details: row[3]
  }));
}

function adminEndOfShift(ldap, shift) {
  logToSheet(ldap, "End of Shift", `Shift Ended: ${shift}`);
  return { success: true };
}

function fetchUserQueue(reviewer) {
  try {
    const sheetData = getSheetData('Tickets');
    if (!sheetData) return [];
    const { headers, rows } = sheetData;
    const ldapIdx = headers.indexOf("Reviewer's LDAP");
    const tierIdx = headers.indexOf("Tier");
    let sloIdx = headers.findIndex(h => {
      const txt = String(h).toLowerCase().trim();
      return txt.includes('hrs remaining') || txt.includes('hours remaining') || txt.includes('hours before slo') || txt.includes('slo status');
    });
    if (ldapIdx === -1) return [];

    const cleanReviewer = reviewer ? String(reviewer).toLowerCase().trim() : "";
    let tickets = rows.filter(row => {
      const rowLdap = row[ldapIdx] ? String(row[ldapIdx]).toLowerCase().trim() : "";
      return rowLdap === cleanReviewer;
    });

    const props = PropertiesService.getScriptProperties();
    let ratioRes = 1;
    let ratioBrand = 3;
    let filterType = 'ratio';

    const shifts = ['Graveyard Shift', 'Morning Shift'];
    for (let shift of shifts) {
       const shiftKey = 'automation_' + shift.replace(/\s/g, '');
       if (props.getProperty(shiftKey + '_active') === 'true') {
           filterType = props.getProperty(shiftKey + '_filter_type') || 'ratio';
           ratioRes = parseInt(props.getProperty(shiftKey + '_ratio_res')) || 1;
           ratioBrand = parseInt(props.getProperty(shiftKey + '_ratio_brand')) || 3;
           break;
       }
    }

    const sortBySlo = (arr) => {
       arr.sort((a, b) => {
          if (sloIdx === -1) return 0;
          let valA = parseFloat(a[sloIdx]);
          let valB = parseFloat(b[sloIdx]);
          if (isNaN(valA) && isNaN(valB)) return 0;
          if (isNaN(valA)) return 1;
          if (isNaN(valB)) return -1;
          return valA - valB;
       });
    };

    let arrangedTickets = [];

    if (filterType === 'breach') {
        arrangedTickets = [...tickets];
        sortBySlo(arrangedTickets);
    } else if (filterType === 'tier') {
        let restricted = [];
        let branding = [];
        let others = [];
        
        tickets.forEach(t => {
           let tier = tierIdx !== -1 ? String(t[tierIdx]).toLowerCase() : "";
           if (tier.includes("restricted")) restricted.push(t);
           else if (tier.includes("branding")) branding.push(t);
           else others.push(t);
        });
        sortBySlo(restricted);
        sortBySlo(branding);
        sortBySlo(others);
        
        arrangedTickets = [...restricted, ...branding, ...others];
    } else {
        let restricted = [];
        let branding = [];
        let others = [];

        tickets.forEach(t => {
           let tier = tierIdx !== -1 ? String(t[tierIdx]).toLowerCase() : "";
           if (tier.includes("restricted")) restricted.push(t);
           else if (tier.includes("branding")) branding.push(t);
           else others.push(t);
        });

        sortBySlo(restricted);
        sortBySlo(branding);
        sortBySlo(others);

        while (restricted.length > 0 || branding.length > 0 || others.length > 0) {
           for (let i = 0; i < ratioRes && restricted.length > 0; i++) {
               arrangedTickets.push(restricted.shift());
           }
           for (let i = 0; i < ratioBrand && branding.length > 0; i++) {
               arrangedTickets.push(branding.shift());
           }
           if (others.length > 0) {
               arrangedTickets.push(others.shift());
           }
        }
    }
    return arrangedTickets.map(row => row.map(cell => String(cell)));
  } catch (e) { throw e; }
}

function getReviewerStats(reviewer) {
  try {
    const sheetData = getSheetData('Tickets');
    if (!sheetData) return null;

    const { headers, rows } = sheetData;
    const ldapIdx = headers.indexOf("Reviewer's LDAP");
    const tierIdx = headers.indexOf("Tier");
    const statusIdx = headers.indexOf("Status");
    
    let sloIdx = headers.findIndex(h => {
      const txt = String(h).toLowerCase().trim();
      return txt.includes('hrs remaining') || txt.includes('hours remaining') || txt.includes('hours before slo') || txt.includes('slo status');
    });

    if (ldapIdx === -1) return null;

    const cleanReviewer = reviewer ? String(reviewer).toLowerCase().trim() : "";
    let stats = { totalTickets: 0, totalBreachedSLO: 0, totalRestricted: 0, totalBranding: 0, totalResolved: 0 };
    
    rows.forEach(row => {
      const rowLdap = row[ldapIdx] ? String(row[ldapIdx]).toLowerCase().trim() : "";
      if (rowLdap === cleanReviewer) {
        stats.totalTickets++;
        const tier = tierIdx !== -1 ? String(row[tierIdx]) : "";
        const status = statusIdx !== -1 ? String(row[statusIdx]).toLowerCase() : "";
        let sloVal = sloIdx !== -1 ? parseFloat(row[sloIdx]) : NaN;
        if (!isNaN(sloVal) && sloVal < 0) stats.totalBreachedSLO++;
        if (tier === "Restricted") stats.totalRestricted++;
        if (tier === "Branding") stats.totalBranding++;
        if (status === "resolved" || status === "escalated") stats.totalResolved++;
      }
    });
    return stats;
  } catch (e) { return null; }
}

function getTicketHeaders() {
  const data = getSheetData('Tickets');
  return data ? data.headers : [];
}

function getAdminGeneralSummary() {
  const data = getSheetData('Tickets');
  if (!data) return { totalTickets: 0, totalBranding: 0, totalRestricted: 0, totalBreached: 0 };
  const { headers, rows } = data;
  const ticketIdIdx = headers.indexOf('Ticket ID');
  const tierIdx = headers.indexOf('Tier');
  let sloIdx = headers.findIndex(h => {
      const txt = String(h).toLowerCase().trim();
      return txt.includes('hrs remaining') || txt.includes('hours remaining') || txt.includes('hours before slo') || txt.includes('slo status');
  });

  let t = 0, b = 0, r = 0, s = 0;
  rows.forEach(row => {
    if (row[ticketIdIdx]) t++;
    if (row[tierIdx] === 'Branding') b++;
    if (row[tierIdx] === 'Restricted') r++;
    let sloVal = sloIdx !== -1 ? parseFloat(row[sloIdx]) : NaN;
    if (!isNaN(sloVal) && sloVal < 0) s++;
  });
  return { totalTickets: t, totalBranding: b, totalRestricted: r, totalBreached: s };
}

function getTeamsByShift(shift) {
  if (!shift) return [];
  const data = getSheetData('Teams');
  if (!data) return [];
  const { headers, rows } = data;
  const leadIdx = headers.indexOf('Team Lead');
  const shiftIdx = headers.indexOf('Shift');
  if (leadIdx === -1 || shiftIdx === -1) return [];
  
  const normalizedShift = shift.replace(/ Shift$/i, '').trim().toLowerCase();
  const leads = rows.filter(r => String(r[shiftIdx]).trim().toLowerCase() === normalizedShift).map(r => r[leadIdx]);
  return [...new Set(leads)].filter(Boolean).map(l => String(l).trim());
}

function getAdminTicketSummaryByClassification() {
  const data = getSheetData('Tickets');
  if (!data) return { error: 'Tickets sheet missing' };
  const { headers, rows } = data;
  const statusIdx = headers.indexOf('Status');
  const tierIdx = headers.indexOf('Tier');
  const revIdx = headers.indexOf("Reviewer's LDAP");
  const leadIdx = headers.indexOf('Team Lead');
  let sloIdx = headers.findIndex(h => {
      const txt = String(h).toLowerCase().trim();
      return txt.includes('hrs remaining') || txt.includes('hours remaining') || txt.includes('hours before slo') || txt.includes('slo status');
  });

  if (statusIdx === -1 || tierIdx === -1) return { error: 'Columns missing' };
  const sum = { Restricted: { total: 0, breached: 0 }, Branding: { total: 0, breached: 0 } };
  
  rows.forEach(r => {
    const rev = r[revIdx], stat = String(r[statusIdx]).toLowerCase(), tier = r[tierIdx], lead = r[leadIdx];
    let sloVal = sloIdx !== -1 ? parseFloat(r[sloIdx]) : NaN;
    if (!rev && stat !== 'resolved' && stat !== 'escalated' && !lead) {
      if (sum[tier]) {
        sum[tier].total++;
        if (!isNaN(sloVal) && sloVal < 0) sum[tier].breached++;
      }
    }
  });
  return sum;
}

function getLdapToTeamLeadMap() {
  const data = getSheetData('Reviewers');
  if (!data) return {};
  const { headers, rows } = data;
  const leadIdx = headers.indexOf('Team Lead'), ldapIdx = headers.indexOf('LDAP');
  if (leadIdx === -1 || ldapIdx === -1) return {};
  const map = {};
  rows.forEach(r => { if (r[ldapIdx] && r[leadIdx]) map[String(r[ldapIdx]).trim()] = String(r[leadIdx]).trim(); });
  return map;
}

function adminAutoAssignReviewersByClassification(teamLeads, classification, batchLimit, globalCap, requestorLdap) {
  if (!teamLeads || teamLeads.length === 0) return { updatedCount: 0 };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: 'System is currently processing another batch. Please try again.' };
  
  try {
    const sheet = getSheet('Tickets');
    const range = sheet.getDataRange();
    const data = range.getValues();
    const headers = data[0];
    
    const leadIdx = headers.indexOf('Team Lead');
    const ldapIdx = headers.indexOf("Reviewer's LDAP");
    const statusIdx = headers.indexOf('Status');
    const tierIdx = headers.indexOf('Tier');
    let sloIdx = headers.findIndex(h => {
      const txt = String(h).toLowerCase().trim();
      return txt.includes('hrs remaining') || txt.includes('hours remaining') || txt.includes('slo');
    });

    let ticketQueue = data.slice(1).map((row, index) => {
      let priorityVal = parseFloat(row[sloIdx]);
      return { data: row, arrayIndex: index + 1, priority: isNaN(priorityVal) ? 999 : priorityVal };
    }).sort((a, b) => a.priority - b.priority);

    const currentShift = PropertiesService.getScriptProperties().getProperty('active_automation_shift') || "Morning Shift"; 
    const performanceData = getShiftDetails(currentShift);
    
    let allAvailableLdaps = [];
    let currentLoadMap = {};
    
    teamLeads.forEach(tl => {
      const ldaps = getLdapForTeamLead(tl).filter(l => !getExemptLdaps(tl).includes(l));
      ldaps.forEach(ldap => {
        allAvailableLdaps.push(ldap);
        let count = 0;
        for (let team in performanceData) {
          let member = performanceData[team].find(m => m.name === ldap);
          if (member) count += member.assigned;
        }
        currentLoadMap[ldap] = count;
      });
    });

    let updatedCount = 0;
    let sheetUpdated = false;
    let batchTracker = allAvailableLdaps.reduce((acc, ldap) => { acc[ldap] = 0; return acc; }, {});
    const leadMap = getLdapToTeamLeadMap();

    for (let item of ticketQueue) {
      const row = item.data;
      const isUnassigned = !row[ldapIdx] && !row[leadIdx] && row[statusIdx] === "";
      const classificationMatch = (classification === 'ALL' || row[tierIdx] === classification);
      
      if (isUnassigned && classificationMatch) {
        let assignedLdap = allAvailableLdaps.find(ldap => 
          currentLoadMap[ldap] < globalCap && batchTracker[ldap] < batchLimit
        );
        
        if (assignedLdap) {
          data[item.arrayIndex][ldapIdx] = assignedLdap;
          data[item.arrayIndex][leadIdx] = leadMap[assignedLdap];
          
          currentLoadMap[assignedLdap]++;
          batchTracker[assignedLdap]++;
          updatedCount++;
          sheetUpdated = true;
        }
      }
    }

    if (sheetUpdated) { 
        range.setValues(data);
    }

    if (updatedCount > 0 && requestorLdap) {
      logToSheet(requestorLdap, "Auto-Assign", `Assigned ${updatedCount} ${classification} tickets.`);
    }
    
    return { updatedCount };
  } finally {
    lock.releaseLock();
  }
}

function adminBatchUnassign(reviewersToUnassign, requestorLdap) {
  if (!reviewersToUnassign || reviewersToUnassign.length === 0) return 0;
  
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error("System is busy. Please try again.");
  
  try {
    const sheet = getSheet('Tickets');
    if (!sheet) throw new Error("Tickets sheet not found");

    const range = sheet.getDataRange();
    const data = range.getValues();
    const headers = data[0];
    const ldapIdx = headers.indexOf("Reviewer's LDAP");
    const leadIdx = headers.indexOf("Team Lead");
    const statusIdx = headers.indexOf("Status");
    
    if (ldapIdx === -1 || leadIdx === -1) throw new Error("Critical columns missing");

    let unassignCount = 0;
    let sheetUpdated = false;

    for (let i = 1; i < data.length; i++) {
      const rowLdap = String(data[i][ldapIdx]).trim();
      const rowStatus = statusIdx !== -1 ? String(data[i][statusIdx]).trim() : "";
      if (reviewersToUnassign.includes(rowLdap) && rowStatus === "") {
        data[i][ldapIdx] = "";
        data[i][leadIdx] = "";
        unassignCount++;
        sheetUpdated = true;
      }
    }
    
    if (sheetUpdated) { 
        range.setValues(data);
    }
    
    if (unassignCount > 0 && requestorLdap) {
      logToSheet(requestorLdap, "Batch Unassign", `Unassigned ${unassignCount} tickets from ${reviewersToUnassign.length} reviewers.`);
    }

    return unassignCount;
  } finally {
    lock.releaseLock();
  }
}

function getLdapForTeamLead(teamLead) {
  const data = getSheetData('Reviewers');
  if (!data) return [];
  const { headers, rows } = data;
  const leadIdx = headers.indexOf('Team Lead');
  const ldapIdx = headers.indexOf('LDAP');
  const normalizedInputLead = String(teamLead).trim().toLowerCase();
  
  return rows.filter(row => {
    const reviewerLead = row[leadIdx] ? String(row[leadIdx]).trim().toLowerCase() : '';
    return reviewerLead === normalizedInputLead && row[ldapIdx];
  }).map(row => row[ldapIdx]);
}

function getTeamLeadLdapList(teamLead) { 
    return getLdapForTeamLead(teamLead); 
}

function setExemptLdaps(teamLead, ldapList) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const normalizedLead = String(teamLead).trim().toLowerCase();
  scriptProperties.setProperty('exempt_' + normalizedLead, JSON.stringify(ldapList));
  return true;
}

function getExemptLdaps(teamLead) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const normalizedLead = String(teamLead).trim().toLowerCase();
  const data = scriptProperties.getProperty('exempt_' + normalizedLead);
  return data ? JSON.parse(data) : [];
}

function manualTicketAssignment(ticketId, tier, reviewerLdap, requestorLdap) {
  const sheet = getSheet('Tickets');
  if (!sheet) return { error: "Tickets sheet missing" };
  
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf('Ticket ID');
  const ldapIdx = headers.indexOf("Reviewer's LDAP");
  const tierIdx = headers.indexOf('Tier');
  const leadIdx = headers.indexOf('Team Lead');
  
  if (idIdx === -1 || ldapIdx === -1) return { error: "Columns missing" };
  
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() === String(ticketId).trim()) {
      rowIndex = i + 1;
      break;
    }
  }

  if (rowIndex === -1) return { error: "Ticket ID not found." };
  
  const leadMap = getLdapToTeamLeadMap();
  const cleanLdap = String(reviewerLdap).trim();
  const newTeamLead = leadMap[cleanLdap];
  
  if (!newTeamLead) return { error: "Reviewer LDAP not found in roster." };

  sheet.getRange(rowIndex, ldapIdx + 1).setValue(cleanLdap);
  if (tierIdx !== -1) sheet.getRange(rowIndex, tierIdx + 1).setValue(tier);
  if (leadIdx !== -1) sheet.getRange(rowIndex, leadIdx + 1).setValue(newTeamLead);
  
  if(requestorLdap) logToSheet(requestorLdap, "Manual Assign", `Ticket ${ticketId} to ${cleanLdap}`);

  return { success: true, message: `Assigned ${ticketId} to ${cleanLdap} (${tier}).` };
}

function getAccountsData() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('Accounts');
  if (!sheet) {
    sheet = ss.insertSheet('Accounts');
    sheet.appendRow(['LDAP', 'Password', 'AccountType', 'DateRegistered']);
  }
  return sheet.getDataRange().getValues();
}

function registerAccount(ldap, password, type, shiftContext) {
  const cleanLdap = String(ldap).trim().toLowerCase();
  const accounts = getAccountsData();
  const exists = accounts.some(r => String(r[0]).toLowerCase() === cleanLdap && r[2] === type);
  if (exists) return { error: "Account exists" };
  
  const ss = SpreadsheetApp.openById(SHEET_ID);
  ss.getSheetByName('Accounts').appendRow([cleanLdap, hashPassword(password), type, new Date()]);
  return { success: true };
}

function loginAccount(ldap, password, type, shiftContext) {
  if (ldap === SUPER_USER_LDAP && hashPassword(password) === SUPER_USER_HASH) {
     if(type === 'Admin') logToSheet('SuperUser', 'Login', 'Global Admin Access');
     return { success: true, isSuperUser: true };
  }
  
  const cleanLdap = String(ldap).trim().toLowerCase();
  const accounts = getAccountsData();
  const user = accounts.find(r => String(r[0]).toLowerCase() === cleanLdap && r[2] === type);
  if (!user) return { error: "Account not found" };
  
  const storedPass = String(user[1]);
  if (storedPass !== hashPassword(password)) {
      if (storedPass === String(password)) {
         upgradePasswordToHash(cleanLdap, type, hashPassword(password));
      } else {
         return { error: "Incorrect password" };
      }
  }

  if (type === 'Admin') {
     const isAuthorized = checkAdminAccess(shiftContext, cleanLdap);
     if (!isAuthorized) return { error: "Access Denied for this shift." };
     logToSheet(cleanLdap, 'Login', `Shift: ${shiftContext}`);
  }
  return { success: true, isSuperUser: false };
}

function upgradePasswordToHash(targetLdap, type, newHash) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('Accounts');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase() === targetLdap && data[i][2] === type) {
      sheet.getRange(i + 1, 2).setValue(newHash);
      break;
    }
  }
}

function checkAdminAccess(shift, ldap) {
  const teams = getTeamsByShift(shift);
  return teams.length > 0;
}

function superUserResetPassword(targetLdap, newPassword, requestorLdap) {
  if (requestorLdap !== 'admin' && requestorLdap !== 'supuser') return { error: "Unauthorized." };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: "System busy. Try again." };
  
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName('Accounts');
    const range = sheet.getDataRange();
    const data = range.getValues();
    let found = false;
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase() === String(targetLdap).toLowerCase()) {
        data[i][1] = hashPassword(newPassword);
        found = true;
        break;
      }
    }
    
    if (found) {
      range.setValues(data);
      logToSheet(requestorLdap, "Password Reset", `Reset for ${targetLdap}`);
      return { success: true, message: `Password updated for ${targetLdap}` };
    }
    return { error: "Target account not found." };
  } finally {
    lock.releaseLock();
  }
}

function getShiftDetails(shiftName) {
  const teams = getTeamsByShift(shiftName); 
  if (!teams || teams.length === 0) return {};
  const data = getSheetData('Tickets');
  if (!data) return {};
  
  const { headers, rows } = data;
  const leadIdx = headers.indexOf('Team Lead');
  const ldapIdx = headers.indexOf("Reviewer's LDAP");
  const statusIdx = headers.indexOf('Status');
  const ticketIdIdx = headers.indexOf('Ticket ID');
  
  if (leadIdx === -1 || ldapIdx === -1 || ticketIdIdx === -1) return {};

  const report = {};
  teams.forEach(team => { report[team] = []; }); 

  const allReviewers = getSheetData('Reviewers').rows;
  const revLeadIdx = getSheetData('Reviewers').headers.indexOf('Team Lead');
  const revLdapIdx = getSheetData('Reviewers').headers.indexOf('LDAP');
  
  allReviewers.forEach(r => {
     const lead = String(r[revLeadIdx]).trim();
     const ldap = String(r[revLdapIdx]).trim();
     if(teams.includes(lead)) {
        if(!report[lead]) report[lead] = [];
        if(!report[lead].some(m => m.name === ldap)) {
            report[lead].push({ name: ldap, assigned: 0, resolved: 0, activeTickets: [] });
        }
     }
  });
  
  rows.forEach(row => {
    const ticketLead = String(row[leadIdx]).trim();
    const reviewer = String(row[ldapIdx]).trim();
    const status = String(row[statusIdx]).toLowerCase();
    const ticketId = String(row[ticketIdIdx]);
    
    if (teams.includes(ticketLead) && reviewer && report[ticketLead]) {
      const member = report[ticketLead].find(m => m.name === reviewer);
      if (member) {
         member.assigned++;
         if (status === 'resolved' || status === 'escalated') {
             member.resolved++;
         } else {
            if(ticketId) member.activeTickets.push(ticketId);
         }
      }
    }
  });
  return report;
}

function getShiftKey(shift, suffix) {
  return 'automation_' + String(shift).replace(/\s/g, '') + '_' + suffix;
}

function toggleAutomation(shift, teams, startTime, endTime, requestorLdap, filterType, ratioRes, ratioBrand) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const activeKey = getShiftKey(shift, 'active');
  const currentStatus = scriptProperties.getProperty(activeKey);
  
  if (currentStatus === 'true') {
    scriptProperties.deleteProperty(activeKey);
    scriptProperties.deleteProperty(getShiftKey(shift, 'admin'));
    deleteAutomationTrigger();
    logToSheet(requestorLdap, "Automation", `Stopped for ${shift}`);
    return { active: false };
  } else {
    scriptProperties.setProperty(activeKey, 'true');
    scriptProperties.setProperty(getShiftKey(shift, 'teams'), JSON.stringify(teams));
    scriptProperties.setProperty(getShiftKey(shift, 'admin'), requestorLdap);
    scriptProperties.setProperty(getShiftKey(shift, 'start_time'), startTime);
    scriptProperties.setProperty(getShiftKey(shift, 'end_time'), endTime);
    scriptProperties.setProperty(getShiftKey(shift, 'filter_type'), filterType || 'ratio');
    scriptProperties.setProperty(getShiftKey(shift, 'ratio_res'), ratioRes !== undefined ? ratioRes : 1);
    scriptProperties.setProperty(getShiftKey(shift, 'ratio_brand'), ratioBrand !== undefined ? ratioBrand : 3);
    addAutomationLog(shift, `Automation started by ${requestorLdap}`);
    createAutomationTrigger();
    logToSheet(requestorLdap, "Automation", `Started for ${shift}`);
    return { active: true };
  }
}

function getAutomationStatus(targetShift) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const activeKey = getShiftKey(targetShift, 'active');
  const active = scriptProperties.getProperty(activeKey) === 'true';
  const log = JSON.parse(scriptProperties.getProperty(getShiftKey(targetShift, 'log')) || '[]');
  return { active: active, log: log.slice(-20) };
}

function createAutomationTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  const exists = triggers.some(t => t.getHandlerFunction() === 'runAutomation');
  if (!exists) ScriptApp.newTrigger('runAutomation').timeBased().everyMinutes(5).create();
}

function deleteAutomationTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'runAutomation') ScriptApp.deleteTrigger(trigger);
  });
}

function addAutomationLog(shift, message) {
  const scriptProperties = PropertiesService.getScriptProperties();
  const logKey = getShiftKey(shift, 'log');
  const log = JSON.parse(scriptProperties.getProperty(logKey) || '[]');
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');
  log.push({ timestamp: timestamp, message: message });
  if (log.length > 50) log.shift(); 
  scriptProperties.setProperty(logKey, JSON.stringify(log));
}

function runAutomation() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  
  try {
    const shifts = ['Graveyard Shift', 'Morning Shift'];
    const props = PropertiesService.getScriptProperties();
    const currentTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');

    shifts.forEach(shift => {
      if (props.getProperty(getShiftKey(shift, 'active')) === 'true') {
        const start = props.getProperty(getShiftKey(shift, 'start_time'));
        const end = props.getProperty(getShiftKey(shift, 'end_time'));
        const adminLdap = props.getProperty(getShiftKey(shift, 'admin'));
        
        if (isWithinTimeWindow(currentTime, start, end)) {
          const teams = JSON.parse(props.getProperty(getShiftKey(shift, 'teams')) || '[]');
          const filterType = props.getProperty(getShiftKey(shift, 'filter_type')) || 'ratio';
          const ratioRes = parseInt(props.getProperty(getShiftKey(shift, 'ratio_res'))) || 1;
          const ratioBrand = parseInt(props.getProperty(getShiftKey(shift, 'ratio_brand'))) || 3;
          
          let assignedR = 0, assignedB = 0, assignedAll = 0;
          
          if (filterType === 'ratio') {
              assignedR = adminAutoAssignReviewersByClassification(teams, 'Restricted', ratioRes, 35, null).updatedCount;
              assignedB = adminAutoAssignReviewersByClassification(teams, 'Branding', ratioBrand, 35, null).updatedCount;
          } else if (filterType === 'tier') {
              assignedR = adminAutoAssignReviewersByClassification(teams, 'Restricted', 4, 35, null).updatedCount;
              assignedB = adminAutoAssignReviewersByClassification(teams, 'Branding', 4, 35, null).updatedCount;
          } else if (filterType === 'breach') {
              assignedAll = adminAutoAssignReviewersByClassification(teams, 'ALL', 4, 35, null).updatedCount;
          }
          
          const summary = getAdminTicketSummaryByClassification();
          const totalBreached = (summary.Restricted?.breached || 0) + (summary.Branding?.breached || 0);
          
          let logMsg = `Admin: ${adminLdap} | `;
          if (filterType === 'breach') {
             logMsg += `Assigned: ${assignedAll} (Strict Breach).`;
          } else {
             logMsg += `Assigned: ${assignedR} Res, ${assignedB} Brand.`;
          }
          logMsg += `| Unassigned Breached: ${totalBreached}`;
          
          if (assignedR > 0 || assignedB > 0 || assignedAll > 0 || totalBreached > 0) {
            addAutomationLog(shift, logMsg);
          }
        }
      }
    });
  } catch(e) { 
      console.error(e); 
  } finally { 
      lock.releaseLock(); 
  }
}

function isWithinTimeWindow(current, start, end) {
  if (start <= end) {
    return current >= start && current <= end;
  } else {
    return current >= start || current <= end;
  }
}