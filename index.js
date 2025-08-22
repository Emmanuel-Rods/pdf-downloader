import xlsx from "xlsx";
import axios from "axios";
import * as cheerio from "cheerio";
import fs from "fs";
import path from "path";

const filePath =
  "C:\\Users\\itsro\\Downloads\\2025 Ofsted Childrens Home Master.xlsx";
// Read the workbook
const workbook = xlsx.readFile(filePath);

const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];

const data = xlsx.utils.sheet_to_json(sheet, { header: 1 });

const URNs = data
  .slice(1)
  .map((row) => row[1])
  .filter((cell) => cell !== undefined);

// console.log(URNs);

// for (let urn of URNs) {
//   console.log(urn);
// }

//https://reports.ofsted.gov.uk/provider/2/2674455

async function fetchPDFlinks(urn) {
  const url = `https://reports.ofsted.gov.uk/provider/2/${urn}`;
  const { data: html } = await axios.get(url, {
    headers: {
      "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
    },
    responseType: "text",
  });

  const $ = cheerio.load(html);

  //extraction
  const results = [];

  $("ol.timeline li").each((_, el) => {
    const date = $(el).find("p.timeline__date").text().trim();
    const linkElement = $(el).find("a.publication-link");

    const title = linkElement
      .contents() // all child nodes (text + elements)
      .filter((_, el) => el.type === "text") // keep only text nodes
      .text()
      .trim();
    const link = linkElement.attr("href");

    if (date && title && link) {
      results.push({
        urn,
        date,
        title,
        link,
      });
    }
  });

  //   console.log(results);
  return results;
}

// fetchPDFlinks("2674455");

function sanitizeFileName(name) {
  return name.replace(/[<>:"/\\|?*]+/g, "").trim();
}

async function downloadReport(report) {
  const { urn, date, title, link } = report;

  const bigFolder = path.resolve("all_reports");
  if (!fs.existsSync(bigFolder)) {
    fs.mkdirSync(bigFolder, { recursive: true });
  }

  const urnFolder = path.join(bigFolder, String(urn));
  if (!fs.existsSync(urnFolder)) {
    fs.mkdirSync(urnFolder, { recursive: true });
  }

  const fileName = `${urn} - ${sanitizeFileName(date)} - ${sanitizeFileName(
    title
  )}.pdf`;
  const filePath = path.join(urnFolder, fileName);
  try {
    const response = await axios.get(link, { responseType: "arraybuffer" });
    fs.writeFileSync(filePath, response.data); // Save the PDF
    console.log(`✅ Saved: ${filePath}`);
  } catch (err) {
    console.error(`❌ Failed to download: ${filePath}`, err.message);
  }
}

async function all() {
  for (let urn of URNs) {
    const PDFs = await fetchPDFlinks(urn);
    for (let pdf of PDFs) {
      await downloadReport(pdf);
    }
  }
}
all();
