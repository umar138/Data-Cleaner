// Run ONCE:  npm run license:init
// Creates your secret signing key (seller/private.pem) and the public key bundled in the app.
const crypto = require("crypto"), fs = require("fs"), path = require("path");
const root = path.join(__dirname, ".."), dir = path.join(root, "seller"), priv = path.join(dir, "private.pem");
if (fs.existsSync(priv)) { console.error("seller/private.pem already exists. Not overwriting (old keys would stop working)."); process.exit(1); }
const { publicKey, privateKey } = crypto.generateKeyPairSync("ed25519");
fs.mkdirSync(dir, { recursive: true });
fs.writeFileSync(priv, privateKey.export({ type: "pkcs8", format: "pem" }), { mode: 0o600 });
fs.writeFileSync(path.join(root, "public-key.json"), JSON.stringify({ publicKeyPem: publicKey.export({ type: "spki", format: "pem" }) }, null, 2));
console.log("Done.\n- seller/private.pem  = SECRET. Back it up. Never share it or ship it.\n- public-key.json      = bundled into the app.\nNow build the app, then create customer keys with: npm run license:keygen -- --name \"Customer Name\"");
