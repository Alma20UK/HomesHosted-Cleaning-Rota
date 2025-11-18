// src/rota.js
import axios from "axios";
import ExcelJS from "exceljs";
import dayjs from "dayjs";

const API_BASE = "https://login.smoobu.com/api";

// Your properties (Duke Street removed)
const PROPERTIES = [
  { id: 2351798, name: "Art Apartment", start: "10AM", end: "4PM" },
  { id: 1872535, name: "Bluestone", start: "10AM", end: "3PM" },
  { id: 1878112, name: "Garden Apartment", start: "10AM", end: "4PM" },
  { id: 1967879, name: "Historic House On The Bridge", start: "10AM", end: "4PM" },
  { id: 1927070, name: "Penthouse Apartment", start: "11AM", end: "4PM" },
  { id: 1962926, name: "River View House", start: "10AM", end: "3PM" },
  { id: 1928258, name: "Sarsen", start: "10AM", end: "3PM" },
];

const COLOURS = [
  "FFCCFFCC", // Art Apartment
  "FFCCE5FF", // Bluestone
  "FFFFCCCC", // Garden Apartment
  "FFCCCCFF", // Historic House
  "FF99CCFF", // Penthouse
  "FFFFCC99", // River View
  "FFFFFF99", // Sarsen
];

async function fetchBookings() {
  const apiKey = process.env.SMOOBU_API_KEY;
  const fromDate = dayjs().format("YYYY-MM-DD");
  const toDate   = dayjs().add(30, "day").format("YYYY-MM-DD");

  const params = {
    departureFrom: fromDate,
    departureTo: toDate,
    showCancellation: false,
    pageSize: 100,
    page: 1,
  };

  let all = [];
  while (true) {
    const res = await axios.get(`${API_BASE}/reservations`, {
      headers: { "Api-Key": apiKey },
      params,
    });
    const data = res.data.bookings || res.data.reservations || [];
    all.push(...data);
    if (!res.data.page_count || params.page >= res.data.page_count) break;
    params.page++;
  }
  return all;
}

function generateRota(bookings) {
  const out = [];
  for (const property of PROPERTIES) {
    const hits = bookings.filter(b => b.apartment && b.apartment.id === property.id);
    hits.forEach(b => {
      if (b.departure) {
        out.push({
          property: property.name,
          date: b.departure,
          start: property.start,
          end: property.end,
        });
      }
    });
  }
  return out.sort((a,b) => new Date(a.date) - new Date(b.date));
}

function autoFitColumns(ws) {
  ws.columns.forEach((col) => {
    let maxLength = 10;
    col.eachCell({ includeEmpty: true }, (cell) => {
      const v = cell.value ? cell.value.toString() : "";
      const len = v.length + 2;
      if (len > maxLength) maxLength = len;
    });
    col.width = maxLength * 1.3;
  });
}

export async function buildExcelBuffer() {
  const bookings = await fetchBookings();
  const rota = generateRota(bookings);

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Cleaning Calendar");

  // Header
  const headers = ["Date", ...PROPERTIES.map(p => p.name + " ")];
  ws.addRow(headers);
  const headerRow = ws.getRow(1);
  headerRow.font = { bold: true, size: 16, name: "Calibri" };
  headerRow.alignment = { horizontal: "center", vertical: "middle", indent: 1 };

  // Dates
  const start = dayjs();
  const end   = start.add(30, "day");
  const days = [];
  for (let d = start; d.isBefore(end, "day"); d = d.add(1, "day")) days.push(d);

  // Rows
  for (const d of days) {
    const row = [d.format("ddd DD MMM")];
    for (const prop of PROPERTIES) {
      const match = rota.find(r => r.property === prop.name && dayjs(r.date).isSame(d, "day"));
      row.push(match ? `${prop.start} - ${prop.end}` : "");
    }
    ws.addRow(row);
  }

  // Style cells, borders, colours, weekend grey only in column A, weekday font 12 / weekend font 11
  ws.eachRow((row, rowNum) => {
    row.eachCell((cell, colNum) => {
      cell.border = { top:{style:"thin"}, left:{style:"thin"}, bottom:{style:"thin"}, right:{style:"thin"} };
      cell.alignment = { horizontal:"center", vertical:"middle" };
      if (rowNum > 1 && colNum > 1) {
        cell.fill = { type:"pattern", pattern:"solid", fgColor:{ argb: COLOURS[colNum - 2] } };
      }
    });

    if (rowNum > 1) {
      const dayStr = row.getCell(1).value.toString().slice(0,3);
      const isWeekend = (dayStr === "Sat" || dayStr === "Sun");
      row.font = { name:"Calibri", size: isWeekend ? 12 : 12 };
      if (isWeekend) {
        const dateCell = row.getCell(1);
        dateCell.fill = { type:"pattern", pattern:"solid", fgColor:{ argb:"FFD9D9D9" } };
      }
    }
  });

  ws.views = [{ state:"frozen", ySplit:1 }];
  autoFitColumns(ws);

  // Return as Buffer (no disk writes in Cloud Run)
  return await wb.xlsx.writeBuffer();
}
