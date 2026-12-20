// Usage: npm run license:keygen -- --name "Ali Khan" [--email a@b.com] [--plan pro] [--days 365] [--machine XXXX-XXXX-XXXX-XXXX]
const crypto = require("crypto"), fs = require("fs"), path = require("path");
const a = process.argv.slice(2), get = (n) => { const i = a.indexOf("--" + n); return i >= 0 ? a[i + 1] : undefined; };
const dir = path.join(__dirname, "..", "seller"), priv = path.join(dir, "private.pem");
if (!fs.existsSync(priv)) { console.error("No private key yet. Run: npm run license:init"); process.exit(1); }
if (!get("name")) { console.error('Missing --name. Example: npm run license:keygen -- --name "Ali Khan" --email ali@mail.com --days 365'); process.exit(1); }
const d = { v: 1, n: get("name"), e: get("email") || "", p: get("plan") || "pro", iat: Date.now() };
if (get("days")) d.exp = Date.now() + Number(get("days")) * 864e5;
if (get("machine")) d.mid = get("machine").toUpperCase();
const p = Buffer.from(JSON.stringify(d)).toString("base64url");
const key = p + "." + crypto.sign(null, Buffer.from(p), crypto.createPrivateKey(fs.readFileSync(priv))).toString("base64url");
fs.appendFileSync(path.join(dir, "issued.csv"), [new Date().toISOString(), d.n, d.e, d.p, d.exp ? new Date(d.exp).toISOString() : "lifetime", d.mid || "any-pc"].map((x) => `"${x}"`).join(",") + "\n");
console.log("\nLICENSE KEY (send this to the customer):\n\n" + key + "\n");
