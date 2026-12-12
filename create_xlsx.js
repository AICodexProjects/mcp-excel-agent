import ExcelJS from "exceljs";

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Заявки");

ws.addRow(["ID", "Клиент", "Проблема", "Статус"]);
ws.addRow([101, "Иван Петров", "Ноутбук не включается", "Новый"]);
ws.addRow([102, "Мария Соколова", "Принтер не печатает", "В работе"]);
ws.addRow([103, "Олег Иванов", "Мерцает монитор", "Готово"]);

await wb.xlsx.writeFile("D:/codex/10/requests.xlsx");
console.log("OK: requests.xlsx создан");