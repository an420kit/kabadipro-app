/**
 * KabadiPro — Free Google Sheets (Excel) Live Database Backend
 *
 * Setup (2 minutes):
 * 1. Open Google Sheets (sheets.new) and create a sheet named "Bookings".
 * 2. Click Extensions -> Apps Script, paste this code, and Save.
 * 3. Click Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone.
 * 4. Copy the Web App URL and POST booking JSON to it from your live app!
 */
function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Bookings") || SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Timestamp", "Order ID", "Status", "Customer Name", "Mobile", "Area", "Address", "GPS Map Link", "Slot Date", "Time Slot", "OTP", "Rough Scrap", "Weighed Items", "Total Kg", "Customer Payout (INR)", "Mandi Resale (INR)", "Net Profit (INR)"]);
  }
  var data = JSON.parse(e.postData.contents);
  sheet.appendRow([
    new Date(),
    data.code || "",
    data.status || "BOOKED",
    data.customerName || "",
    data.phone || "",
    data.areaName || "",
    data.address || "",
    (data.gps && data.gps.mapUrl) ? data.gps.mapUrl : "",
    data.dateStr || "",
    data.timeSlot || "",
    data.otp || "",
    data.roughText || "",
    data.weighedSummary || "",
    data.totalKg || 0,
    data.totalPayout || 0,
    data.totalMandi || 0,
    data.netProfit || 0
  ]);
  return ContentService.createTextOutput(JSON.stringify({ status: "ok" })).setMimeType(ContentService.MimeType.JSON);
}
