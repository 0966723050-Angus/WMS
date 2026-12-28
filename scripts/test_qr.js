// 自我檢查:app.js 的 QR 編碼器產生的圖,用網站掃描功能的 jsQR 要解得回原文。執行:node scripts/test_qr.js
const fs = require("fs"), path = require("path"), assert = require("assert");
const root = path.join(__dirname, "..");
const src = fs.readFileSync(path.join(root, "app.js"), "utf8");
const qrMatrix = new Function(src.slice(src.indexOf("function qrMatrix"), src.indexOf("function qrSvg")) + "return qrMatrix;")();
const jsQR = require(path.join(root, "vendor", "jsQR.min.js"));
for (let len = 1; len <= 42; len++) {
  const text = "5101-20261228001-ABCDEFGHIJKLMNOPQRSTUVWXYZ".slice(0, len);
  const m = qrMatrix(text), n = (m.length + 8) * 4, px = new Uint8ClampedArray(n * n * 4).fill(255);
  for (let y = 0; y < n; y++) for (let x = 0; x < n; x++) {
    if ((m[(y >> 2) - 4] || [])[(x >> 2) - 4]) px.fill(0, (y * n + x) * 4, (y * n + x) * 4 + 3);
  }
  const res = jsQR(px, n, n);
  assert.strictEqual(res && res.data, text, "長度 " + len);
}
assert.throws(() => qrMatrix("x".repeat(43)));
console.log("QR OK(長度 1~42)");
