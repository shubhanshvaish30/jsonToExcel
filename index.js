const fs = require("fs");
const XLSX = require("xlsx");

function convertJsonToExcel(inputFile, outputFile) {
  // 1. Read JSON file
  const jsonData = JSON.parse(fs.readFileSync(inputFile, "utf8"));

  // 2. Find all testcase (ignore metadata keys)
  const testCaseKeys = Object.keys(jsonData).filter(
    k => !["StartTime", "EndTime", "OverallStatus"].includes(k)
  );

  let rows = [];

  // 3. Loop through each testcase and step
  testCaseKeys.forEach(testCaseName => {
    const stepsArray = jsonData[testCaseName];

    stepsArray.forEach(stepObj => {
      const stepName = Object.keys(stepObj)[0]; // e.g. "Step1"
      const stepDetails = stepObj[stepName];

      rows.push({
        "Testcase Name": testCaseName,
        "Step": stepName,
        "Description": stepDetails.Description,
        "Expected Text": stepDetails.ExpectedText,
        "Actual Text": stepDetails.ActualText,
        "Status": stepDetails.Status
      });
    });
  });

  // 4. Add execution summary row
  rows.push({
    "Testcase Name": "Execution Summary",
    "Step": "",
    "Description": `Start: ${jsonData.StartTime}, End: ${jsonData.EndTime}`,
    "Expected Text": "",
    "Actual Text": "",
    "Status": jsonData.OverallStatus
  });

  // 5. Convert rows → worksheet → workbook
  const worksheet = XLSX.utils.json_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "TestResults");

  // 6. Save Excel file
  XLSX.writeFile(workbook, outputFile);

  console.log(`✅ Excel file created: ${outputFile}`);
}

// Run function
convertJsonToExcel("testcase.json", "testcase_report.xlsx");
