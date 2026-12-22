const fs = require("node:fs");
process.chdir(__dirname);
const files = {};
for (const grade of ["10","11","12"]) {
  files[grade] = fs.readdirSync(grade,{withFileTypes:true})
    .filter(f=>f.isFile() && !f.name.startsWith("~$") && /\.xlsx?$/i.test(f.name))
    .map(f=>f.name).sort();
  console.log(grade,files[grade].length);
}
const src = fs.readFileSync("script.js","utf8");
const marker = /\/\* START \*\/[\s\S]*?\/\* END \*\//;
if (!marker.test(src)) throw Error("Thiếu dấu START và END trong script.js");
fs.writeFileSync("script.js",src.replace(marker,()=> "/* START */"+JSON.stringify(files,null,2)+"/* END */"));
