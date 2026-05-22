/**
 * WAA — Workforce Analytics Agent
 * PowerPoint generator using PptxGenJS
 * Usage: node generate_pptx.js <data_json_path> <output_pptx_path>
 */

const pptxgen = require("pptxgenjs");
const fs = require("fs");
const {
  buildTitleSlide,
  buildKPISlide,
  buildWorkforceSlide,
  buildBenchSlide,
  buildContractSlide,
  buildRMSlide,
  buildRMDetailSlide,
  buildThankYouSlide,
} = require("./pptx_slides");

async function main() {
  const dataPath = process.argv[2];
  const outputPath = process.argv[3];

  if (!dataPath || !outputPath) {
    console.error("Usage: node generate_pptx.js <data.json> <output.pptx>");
    process.exit(1);
  }

  const p = JSON.parse(fs.readFileSync(dataPath, "utf8"));
  const genDate = new Date().toLocaleDateString("en-GB", {
    day: "2-digit",
    month: "long",
    year: "numeric",
  });

  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "WAA — Workforce Analytics Agent";
  pres.company = "Team Aurora";
  pres.title = `WAA Dashboard — ${genDate}`;
  pres.subject = "Workforce Analytics Report";

  buildTitleSlide(pres, p, genDate);
  buildKPISlide(pres, p);
  buildWorkforceSlide(pres, p);
  buildBenchSlide(pres, p);
  buildContractSlide(pres, p);
  buildRMSlide(pres, p);
  buildRMDetailSlide(pres, p);
  buildThankYouSlide(pres, p, genDate);

  await pres.writeFile({ fileName: outputPath });
  console.log(`PPT written to ${outputPath}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
