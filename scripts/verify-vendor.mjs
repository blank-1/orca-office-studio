import { createHash } from "node:crypto";
import { readFileSync, readdirSync, statSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const manifestPath = path.join(repoRoot, "scripts", "vendor-manifest.json");
const vendorRoot = path.join(repoRoot, "editor", "vendor");
const manifest = JSON.parse(readFileSync(manifestPath, "utf8"));

const errors = [];
const listed = new Set();

function relative(fullPath) {
  return path.relative(repoRoot, fullPath).replace(/\\/g, "/");
}

function sha256(filePath) {
  return createHash("sha256").update(readFileSync(filePath)).digest("hex");
}

function verifyFile(filePath, expected = {}) {
  const rel = relative(filePath);
  let info;
  try {
    info = statSync(filePath);
  } catch {
    errors.push(`missing: ${rel}`);
    return;
  }
  if (!info.isFile()) {
    errors.push(`not a file: ${rel}`);
    return;
  }
  if (Number.isFinite(expected.bytes) && info.size !== expected.bytes) {
    errors.push(`size mismatch: ${rel} expected ${expected.bytes}, got ${info.size}`);
  }
  if (typeof expected.sha256 === "string") {
    const actual = sha256(filePath);
    if (actual !== expected.sha256.toLowerCase()) {
      errors.push(`sha256 mismatch: ${rel} expected ${expected.sha256}, got ${actual}`);
    }
  }
}

function walk(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) out.push(...walk(full));
    else if (entry.isFile()) out.push(full);
  }
  return out;
}

if (!Array.isArray(manifest.components) || manifest.components.length === 0) {
  errors.push("manifest has no components");
}

for (const component of manifest.components || []) {
  const id = component.id || "(unnamed)";
  const files = Array.isArray(component.files) ? component.files : [];
  if (!files.length) errors.push(`${id}: no files listed`);
  for (const file of files) {
    if (!file?.path) {
      errors.push(`${id}: file entry without path`);
      continue;
    }
    const full = path.resolve(repoRoot, file.path);
    if (!full.startsWith(vendorRoot + path.sep)) {
      errors.push(`${id}: path escapes editor/vendor: ${file.path}`);
      continue;
    }
    listed.add(relative(full));
    verifyFile(full, file);
  }
  for (const licensePath of component.licenseFiles || []) {
    const full = path.resolve(repoRoot, licensePath);
    if (!full.startsWith(vendorRoot + path.sep)) {
      errors.push(`${id}: license path escapes editor/vendor: ${licensePath}`);
      continue;
    }
    listed.add(relative(full));
    verifyFile(full);
  }
}

for (const full of walk(vendorRoot)) {
  const rel = relative(full);
  if (!listed.has(rel)) errors.push(`unlisted vendor file: ${rel}`);
}

if (errors.length) {
  console.error("Vendor verification failed:");
  for (const error of errors) console.error(`  - ${error}`);
  process.exit(1);
}

const fileCount = listed.size;
console.log(
  `Vendor verification passed: ${manifest.components.length} components, ${fileCount} files matched manifest.`,
);
