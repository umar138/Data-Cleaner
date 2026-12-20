// Offline license verification (Ed25519 signed keys). Runs in the Electron main process.
const fs = require("fs"), path = require("path"), os = require("os"), crypto = require("crypto");
let userDir = null;
const setDir = (d) => { userDir = d; };

function machineId() {
  const macs = Object.values(os.networkInterfaces()).flat()
    .filter((i) => i && !i.internal && i.mac && i.mac !== "00:00:00:00:00:00").map((i) => i.mac).sort();
  const raw = [os.platform(), os.arch(), (os.cpus()[0] || {}).model || "", macs[0] || ""].join("|");
  return crypto.createHash("sha256").update(raw).digest("hex").toUpperCase().slice(0, 16).match(/.{4}/g).join("-");
}
function publicKey() {
  try { return crypto.createPublicKey(JSON.parse(fs.readFileSync(path.join(__dirname, "public-key.json"), "utf8")).publicKeyPem); }
  catch { return null; }
}
function verify(key) {
  const pk = publicKey();
  if (!pk) return { ok: false, error: "This build has no license public key. Run: npm run license:init" };
  const [p, s] = String(key || "").replace(/\s+/g, "").split(".");
  if (!p || !s) return { ok: false, error: "Invalid license key format." };
  let ok = false;
  try { ok = crypto.verify(null, Buffer.from(p), pk, Buffer.from(s, "base64url")); } catch {}
  if (!ok) return { ok: false, error: "Invalid license key." };
  let d; try { d = JSON.parse(Buffer.from(p, "base64url").toString()); } catch { return { ok: false, error: "Corrupted license key." }; }
  if (d.exp && Date.now() > d.exp) return { ok: false, error: "This license expired on " + new Date(d.exp).toLocaleDateString() + "." };
  if (d.mid && d.mid !== machineId()) return { ok: false, error: "This key is locked to a different computer." };
  return { ok: true, data: d, key: p + "." + s };
}
const file = () => path.join(userDir, "license.json");
function status() {
  const base = { licensed: false, machineId: machineId() };
  try {
    const v = verify(JSON.parse(fs.readFileSync(file(), "utf8")).key);
    if (v.ok) return { ...base, licensed: true, name: v.data.n, email: v.data.e, plan: v.data.p || "pro", exp: v.data.exp || null, bound: !!v.data.mid };
    return { ...base, error: v.error };
  } catch { return base; }
}
function activate(key) {
  const v = verify(key);
  if (!v.ok) return { ...status(), error: v.error };
  fs.mkdirSync(userDir, { recursive: true });
  fs.writeFileSync(file(), JSON.stringify({ key: v.key }));
  return status();
}
function deactivate() { try { fs.unlinkSync(file()); } catch {} return status(); }
module.exports = { setDir, machineId, status, activate, deactivate, verify };
