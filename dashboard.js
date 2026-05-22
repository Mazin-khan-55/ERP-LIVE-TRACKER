function STYLE_ERP_DASHBOARD() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DASHBOARD");

  sheet.setHiddenGridlines(true);

  // =========================
  // 🖤 FULL BLACK BACKGROUND
  // =========================
  sheet.getRange("A1:Z100")
    .setBackground("#000000")
    .setFontFamily("Poppins")
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("middle")
    .setWrap(true);

  // =========================
  // 🟠 CONTROL BAR (ORANGE EDGE)
  // =========================
  [["A1:B1", "D1:E1", "G1:H1"]].flat().forEach(r => {
    sheet.getRange(r)
      .setBackground("#0B0B0B")
      .setFontColor("#FFA500")
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setBorder(false, false, true, false, false, false, "#FFA500",
        SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  // =========================
  // 📊 KPI CARDS (ORANGE + YELLOW MIX)
  // =========================
  const kpis = [
    ["A4:B4", "#FF8C00"], // orange
    ["D4:E4", "#FFA500"], // orange/yellow
    ["G4:H4", "#FFB300"], // yellow-orange
    ["K3:L3", "#FF6F00"], // deep orange
    ["K5:L5", "#FFD54F"], // yellow
    ["K7:L7", "#FFB300"]  // yellow-orange
  ];

  kpis.forEach(c => {
    sheet.getRange(c[0])
      .setBackground("#111111")
      .setFontColor(c[1])
      .setFontWeight("bold")
      .setFontSize(14)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBorder(true, true, true, true, false, false, c[1],
        SpreadsheetApp.BorderStyle.SOLID);
  });

  // =========================
  // 🟠 ACCENT LEFT BAR (KPI IDENTITY)
  // =========================
  ["A4:A4","D4:D4","G4:G4","K3:K3","K5:K5","K7:K7"].forEach(r=>{
    sheet.getRange(r)
      .setBackground("#FF8C00")
      .setFontColor("#000000")
      .setFontWeight("bold");
  });

  // =========================
  // 📈 MONTHLY COST (INSIGHT PANEL)
  // =========================
  sheet.getRange("A7:B7")
    .setBackground("#0A0A0A")
    .setFontColor("#FFA500")
    .setFontWeight("bold");

  sheet.getRange("A7:B9")
    .setBackground("#111111")
    .setFontColor("#E5E7EB");

  sheet.getRange("A7:A9")
    .setBackground("#FF8C00")
    .setFontColor("#000000")
    .setFontWeight("bold");

  // =========================
  // 📊 FILTERED COST PANEL
  // =========================
  sheet.getRange("G7:I7")
    .setBackground("#0A0A0A")
    .setFontColor("#FFD54F")
    .setFontWeight("bold");

  sheet.getRange("G7:I11")
    .setBackground("#111111");

  // =========================
  // 🏢 CENTRE TABLE (DARK GRID + ORANGE HIGHLIGHT)
  // =========================
  sheet.getRange("A14:B14")
    .setBackground("#0A0A0A")
    .setFontColor("#FFA500")
    .setFontWeight("bold");

  sheet.getRange("A15:B76")
    .setBackground("#111111");

  // zebra effect (subtle depth)
  for (let i = 15; i <= 76; i++) {
    if (i % 2 === 0) {
      sheet.getRange(i, 1, 1, 2).setBackground("#0D0D0D");
    }
  }

  // =========================
  // 📊 STATUS PANEL
  // =========================
  sheet.getRange("G14:H14")
    .setBackground("#0A0A0A")
    .setFontColor("#FFD54F")
    .setFontWeight("bold");

  sheet.getRange("G15:H25")
    .setBackground("#111111")
    .setFontColor("#E5E7EB");

  // =========================
  // 💰 VENDOR PANEL (FINANCE STYLE)
  // =========================
  sheet.getRange("L14:M14")
    .setBackground("#0A0A0A")
    .setFontColor("#FF8C00")
    .setFontWeight("bold");

  sheet.getRange("L15:M24")
    .setBackground("#111111");

  sheet.getRange("L15:M15")
    .setBackground("#1A1A1A")
    .setFontColor("#FFD54F");

  // =========================
  // 📐 STRUCTURE CLEAN
  // =========================
  for (let i = 1; i <= 80; i++) {
    sheet.setRowHeight(i, 28);
  }

  sheet.setColumnWidths(1, 13, 140);
}