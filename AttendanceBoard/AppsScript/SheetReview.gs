// Only used for a container explicitly identified in this project's script properties.
function attendanceReviewLedger_(host){
  const names=host.getSheets().map(s=>s.getName());
  const collision=names.some(name=>Object.prototype.hasOwnProperty.call(AB_SCHEMAS,name)||name==='EVENTS'||name==='POLICY'||name==='SLACK_STATUS'||/^EVENTS_\d{6}$/.test(name));
  return isListingBook_(host)||collision?SpreadsheetApp.create('Attendance Board · UI 테스트'):host;
}
