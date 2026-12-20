const fs = require('fs');
const path = require('path');

const srcPath = path.resolve(__dirname, '..', 'backend', 'simulation_dashboard.html');
const outPath = path.resolve(__dirname, 'dashboardHtml.js');

const html = fs.readFileSync(srcPath, 'utf8');
const content = `// Auto-generated from backend/simulation_dashboard.html\nmodule.exports = ${JSON.stringify(html)};\n`;
fs.writeFileSync(outPath, content, 'utf8');
console.log(`Synced dashboardHtml.js (${Buffer.byteLength(content, 'utf8')} bytes)`);
