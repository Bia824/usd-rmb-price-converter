const fs = require("fs");
const path = require("path");

const htmlPath = path.join(__dirname, "..", "dist", "index.html");
let html = fs.readFileSync(htmlPath, "utf8");

html = html
  .replace(/<script type="module" crossorigin src=/g, "<script defer src=")
  .replace(/<script type="module" src=/g, "<script defer src=")
  .replace(/\s+crossorigin/g, "");

fs.writeFileSync(htmlPath, html, "utf8");
