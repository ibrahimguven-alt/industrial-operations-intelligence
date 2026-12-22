/** Run in Excel Automate. Restores decision links; does NOT call an optimizer. */
function main(workbook: ExcelScript.Workbook) {
  const sh = workbook.getWorksheet("07_OPTIMIZATION");
  const formulas: string[][] = [];
  for (let i = 0; i < 30; i++) {
    formulas.push(["C", "D", "E", "F", "G"].map(c =>
      `=INDEX('08_SCENARIOS'!$${c}$20:$${c}$109,('08_SCENARIOS'!$B$4-1)*30+${i+1})`));
  }
  sh.getRange("I11:M40").setFormulas(formulas);
  workbook.getApplication().calculate(ExcelScript.CalculationType.full);
  console.log("Restored saved-scenario decision links. Input changes still require a new optimization solve.");
}
