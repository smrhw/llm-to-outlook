const fs = require("fs");
const path = require("path");

const root = path.resolve(__dirname, "..");
const dist = path.join(root, "dist");

fs.rmSync(dist, { recursive: true, force: true });
fs.mkdirSync(dist, { recursive: true });

for (const entry of ["src", "assets"]) {
  const source = path.join(root, entry);
  const target = path.join(dist, entry);

  if (!fs.existsSync(source)) {
    throw new Error(`Missing build input: ${entry}`);
  }

  fs.cpSync(source, target, { recursive: true });
}

const prodManifest = path.join(root, "manifest.prod.xml");
if (!fs.existsSync(prodManifest)) {
  throw new Error("Missing build input: manifest.prod.xml");
}
fs.copyFileSync(prodManifest, path.join(dist, "manifest.xml"));

console.log("Built dist/");
