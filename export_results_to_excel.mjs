import fs from "node:fs/promises";
import path from "node:path";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const SUMMARY_FIELDS = [
  "github_org",
  "github_team",
  "github_repo_count",
  "excluded_count",
  "present_count",
  "missing_count",
];

function requireArg(value, label) {
  if (!value) {
    throw new Error(`Missing required argument: ${label}`);
  }
  return value;
}

function columnLabel(columnNumber) {
  let value = columnNumber;
  let result = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

function toMatrix(summary, results) {
  const summaryRows = [
    ["Metric", "Value"],
    ...SUMMARY_FIELDS.map((key) => [key, JSON.stringify(summary[key] ?? "")]),
  ];

  const headers = ["repo", "present_in_sonar", "reason", "match_type", "sonar_name"];
  const resultRows = [
    headers,
    ...results.map((row) => headers.map((header) => row[header] ?? "")),
  ];

  return { summaryRows, resultRows };
}

function applyStandardFont(range) {
  range.format.font.name = "Calibri";
}

async function main() {
  const inputPath = requireArg(process.argv[2], "input JSON path");
  const outputPath = requireArg(process.argv[3], "output XLSX path");

  const rawPayload = await fs.readFile(inputPath, "utf8");
  const payload = JSON.parse(rawPayload);
  const summary = payload.summary ?? {};
  const results = payload.results ?? [];

  const workbook = Workbook.create();

  const summarySheet = workbook.worksheets.add("Summary");
  const { summaryRows, resultRows } = toMatrix(summary, results);
  const summaryRange = summarySheet.getRange(`A1:B${summaryRows.length}`);
  summaryRange.values = summaryRows;
  applyStandardFont(summaryRange);

  const resultsSheet = workbook.worksheets.add("Results");
  const lastColumn = columnLabel(resultRows[0].length);
  const resultsRange = resultsSheet.getRange(`A1:${lastColumn}${resultRows.length}`);
  resultsRange.values = resultRows;
  applyStandardFont(resultsRange);

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);
}

main().catch((error) => {
  console.error(error instanceof Error ? error.message : String(error));
  process.exit(1);
});
