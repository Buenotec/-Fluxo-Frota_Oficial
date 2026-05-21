import Database from "better-sqlite3";
import path from "path";

const db = new Database(path.join(process.cwd(), "maintenance.db"));

const rows = db.prepare("SELECT * FROM maintenance WHERE type = 'estoque'").all();
console.log("Total estoque rows:", rows.length);
if (rows.length > 0) {
  console.log("First row details:", JSON.stringify(rows[0], null, 2));
}

// Sum of value column
const totalVal = db.prepare("SELECT SUM(value) as total FROM maintenance WHERE type = 'estoque'").get() as { total: number };
console.log("Total value in DB:", totalVal.total);
