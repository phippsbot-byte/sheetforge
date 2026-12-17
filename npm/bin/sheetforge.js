#!/usr/bin/env node
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import https from "node:https";
import { fileURLToPath } from "node:url";

const REPO = "phippsbot-byte/sheetforge";
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pkg = JSON.parse(
  fs.readFileSync(path.join(__dirname, "..", "package.json"), "utf8"),
);
const VERSION = `v${pkg.version}`;

function targetTriple() {
  if (process.platform === "darwin" && process.arch === "arm64") {
    return "aarch64-apple-darwin";
  }
  if (process.platform === "linux" && process.arch === "x64") {
    return "x86_64-unknown-linux-gnu";
  }
  console.error(`Unsupported platform ${process.platform}/${process.arch}`);
  process.exit(1);
}

const cacheDir = path.join(os.homedir(), ".cache", "sheetforge", VERSION);
const binPath = path.join(cacheDir, "sheetforge");

function download(url, dest) {
  return new Promise((resolve, reject) => {
    https
      .get(url, { headers: { "User-Agent": "sheetforge-npm" } }, (res) => {
        if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
          return resolve(download(res.headers.location, dest));
        }
        if (res.statusCode !== 200) {
          return reject(new Error(`HTTP ${res.statusCode} downloading ${url}`));
        }
        const out = fs.createWriteStream(dest);
        res.pipe(out);
        out.on("finish", () => out.close(resolve));
        out.on("error", reject);
      })
      .on("error", reject);
  });
}

async function ensureBinary() {
  if (fs.existsSync(binPath)) return binPath;
  fs.mkdirSync(cacheDir, { recursive: true });
  const target = targetTriple();
  const tgz = path.join(cacheDir, "sheetforge.tar.gz");
  const url = `https://github.com/${REPO}/releases/download/${VERSION}/sheetforge-${VERSION}-${target}.tar.gz`;
  await download(url, tgz);
  const tar = spawnSync("tar", ["-xzf", tgz, "-C", cacheDir], { stdio: "inherit" });
  if (tar.status !== 0) process.exit(tar.status || 1);
  fs.unlinkSync(tgz);
  fs.chmodSync(binPath, 0o755);
  return binPath;
}

const bin = await ensureBinary();
const res = spawnSync(bin, process.argv.slice(2), { stdio: "inherit" });
if (res.error) {
  console.error(res.error.message);
  process.exit(1);
}
if (res.signal) {
  process.kill(process.pid, res.signal);
}
process.exit(res.status ?? 1);
