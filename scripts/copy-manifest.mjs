import { copyFileSync, mkdirSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";

const host = process.argv[2];
const manifestPath = process.argv[3]
  ? resolve(process.cwd(), process.argv[3])
  : join(dirname(new URL(import.meta.url).pathname), "../manifest.xml");

const folders = {
  excel: join(homedir(), "Library/Containers/com.microsoft.Excel/Data/Documents/wef"),
  powerpoint: join(homedir(), "Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef")
};

const destinationFolder = folders[host];

if (!destinationFolder) {
  console.error("Usage: bun scripts/copy-manifest.mjs <excel|powerpoint> [manifest.xml]");
  process.exit(1);
}

const destination = join(destinationFolder, "office-clerk-addin-repro.xml");

mkdirSync(destinationFolder, { recursive: true });
copyFileSync(manifestPath, destination);
console.log(destination);
