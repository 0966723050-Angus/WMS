// 自我檢查:集貨狀態規則,與後端「已集貨量」存取(假的 Script Properties)。執行:node scripts/test_pick.js
const fs = require("fs"), path = require("path"), assert = require("assert"), zlib = require("zlib");
const root = path.join(__dirname, "..");
const read = (f) => fs.readFileSync(path.join(root, f), "utf8").replace(/\r\n/g, "\n");
const cut = (s, from, to) => s.slice(s.indexOf(from), s.indexOf(to));

const pickStatus = new Function(cut(read("app.js"), "function pickStatus", "function renderPickDetail") + "return pickStatus;")();
assert.strictEqual(pickStatus({ materialType: "直接材料", needQty: 3 }, 3), "完成");
assert.strictEqual(pickStatus({ materialType: "直接材料", needQty: 3 }, 2), "待料");
assert.strictEqual(pickStatus({ materialType: "直接材料", needQty: 0 }, undefined), "待料");
assert.strictEqual(pickStatus({ materialType: "廠商供料", needQty: 3 }, 3), "NA");

const pickOrderIn = new Function("state", cut(read("app.js"), "function pickOrderIn", "// 狀態:廠商供料") + "return pickOrderIn;")(
  { data: { projects: [{ orders: [{ orderNo: "5101-20261228001" }] }] } });
assert.strictEqual(pickOrderIn(" 5101-20261228001\r\n"), "5101-20261228001");
assert.strictEqual(pickOrderIn("ST-1;5101-20261228001;品名"), "5101-20261228001");
assert.strictEqual(pickOrderIn("5101-20261228002"), "");

const store = {};
const props = { getProperty: (k) => store[k] || null, setProperties: (o) => Object.assign(store, o), deleteProperty: (k) => delete store[k] };
const blob = (b) => ({ getBytes: () => b, getDataAsString: () => b.toString("utf8") });
const Utilities = {
  newBlob: (d) => blob(Buffer.from(d)), gzip: (b) => blob(zlib.gzipSync(b.getBytes())), ungzip: (b) => blob(zlib.gunzipSync(b.getBytes())),
  base64Encode: (b) => b.toString("base64"), base64Decode: (s) => Buffer.from(s, "base64"),
  formatDate: (d) => d.toISOString().slice(0, 10).replace(/-/g, "")
};
const be = new Function("props_", "clip_", "Utilities", cut(read("apps-script/Code.gs"), "function pickRead_", "function readJson_") + "return { read: pickRead_, set: pickSet_ };")(
  () => props, (v, n) => String(v || "").slice(0, n), Utilities);
const me = { email: "a@b" };
assert.ok(be.set({ orderNo: "5101-1", item: "0010|A", qty: 2 }, me).ok);
assert.ok(be.set({ orderNo: "5101-1", item: "0020|B", qty: 0 }, me).ok);
assert.deepStrictEqual(be.read()["5101-1"].q, { "0010|A": 2, "0020|B": 0 });
assert.ok(!be.set({ orderNo: "5101-1", item: "0010|A", qty: -1 }, me).ok);
assert.ok(!be.set({ orderNo: "5101-1", item: "0010|A", qty: "x" }, me).ok);
be.set({ orderNo: "5101-1", item: "0010|A", qty: "" }, me);
be.set({ orderNo: "5101-1", item: "0020|B", qty: null }, me);
assert.deepStrictEqual(be.read(), {});
console.log("集貨 OK");
