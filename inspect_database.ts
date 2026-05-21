import Database from 'better-sqlite3';

function test() {
  const db = new Database('./maintenance.db');
  
  const estoqueStats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance WHERE type = 'estoque'").get() as any;
  const nfStats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance WHERE type = 'nf'").get() as any;
  const totalStats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance").get() as any;

  console.log("Database Stats inside SQLite:");
  console.log("Estoque stats:", estoqueStats);
  console.log("NF stats:", nfStats);
  console.log("Total stats:", totalStats);
}

test();
