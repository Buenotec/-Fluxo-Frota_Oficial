
import fs from "fs";
const content = fs.readFileSync("all_data_part1.csv", "utf8");
const lines = content.split("\n");
console.log("Lines in all_data_part1.csv:", lines.length);
console.log("First 5 lines:");
console.log(lines.slice(0, 5).join("\n"));
