/**
 * Created by Jann Ted lagarde
 * Stable Version - Application Routing & Library Bridge
 **/

function doGet(e) {
  if (e && e.parameter && e.parameter.ticket) {
    return HtmlService.createHtmlOutputFromFile('Tracker')
        .setTitle('Workflow Tracker')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var view = (e && e.parameter && e.parameter.view) ? e.parameter.view : '';
  if (view === 'admin') {
    return HtmlService.createHtmlOutputFromFile('Admin')
        .setTitle('Admin Panel')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else {
    return HtmlService.createHtmlOutputFromFile('Reviewers')
        .setTitle('Reviewer Central')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function loginAccount(ldap, password, type, shiftContext) {
  return WorkflowEngine.loginAccount(ldap, password, type, shiftContext);
}

function registerAccount(ldap, password, type, shiftContext) {
  return WorkflowEngine.registerAccount(ldap, password, type, shiftContext);
}

function adminEndOfShift(ldap, shift) {
  return WorkflowEngine.adminEndOfShift(ldap, shift);
}

function fetchUserQueue(reviewer) {
  return WorkflowEngine.fetchUserQueue(reviewer);
}

function getReviewerStats(reviewer) {
  return WorkflowEngine.getReviewerStats(reviewer);
}

function getTicketHeaders() {
  return WorkflowEngine.getTicketHeaders();
}

function getTeamsByShift(shift) {
  return WorkflowEngine.getTeamsByShift(shift);
}

function getAdminGeneralSummary() {
  return WorkflowEngine.getAdminGeneralSummary();
}

function getAdminTicketSummaryByClassification() {
  return WorkflowEngine.getAdminTicketSummaryByClassification();
}

function adminAutoAssignReviewersByClassification(teamLeads, classification, batchLimit, globalCap, requestorLdap) {
  return WorkflowEngine.adminAutoAssignReviewersByClassification(teamLeads, classification, batchLimit, globalCap, requestorLdap);
}

function toggleAutomation(shift, teams, startTime, endTime, requestorLdap, filterType, ratioRes, ratioBrand) {
  return WorkflowEngine.toggleAutomation(shift, teams, startTime, endTime, requestorLdap, filterType, ratioRes, ratioBrand);
}

function getAutomationStatus(targetShift) {
  return WorkflowEngine.getAutomationStatus(targetShift);
}

function getExemptLdaps(teamLead) {
  return WorkflowEngine.getExemptLdaps(teamLead);
}

function getTeamLeadLdapList(teamLead) {
  return WorkflowEngine.getTeamLeadLdapList(teamLead);
}

function setExemptLdaps(teamLead, ldapList) {
  return WorkflowEngine.setExemptLdaps(teamLead, ldapList);
}

function manualTicketAssignment(ticketId, tier, reviewerLdap, requestorLdap) {
  return WorkflowEngine.manualTicketAssignment(ticketId, tier, reviewerLdap, requestorLdap);
}

function getSheetLogs() {
  return WorkflowEngine.getSheetLogs();
}

function adminBatchUnassign(reviewersToUnassign, requestorLdap) {
  return WorkflowEngine.adminBatchUnassign(reviewersToUnassign, requestorLdap);
}

function getShiftDetails(shiftName) {
  return WorkflowEngine.getShiftDetails(shiftName);
}

function superUserResetPassword(targetLdap, newPassword, requestorLdap) {
  return WorkflowEngine.superUserResetPassword(targetLdap, newPassword, requestorLdap);
}

// Ensure the trigger correctly fires off the automation loop
function runAutomation() {
  return WorkflowEngine.runAutomation();
}