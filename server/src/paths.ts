import { fileURLToPath } from "node:url";
import { resolve, dirname } from "node:path";

// server/src/paths.ts is two levels under the repo root:
//   <repoRoot>/server/src/paths.ts
const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);
export const repoRoot: string = resolve(__dirname, "..", "..");

export const mailDir: string = process.env.MAIL_DIR ?? resolve(repoRoot, "Mail");

export function vbsPath(name: string): string {
  return resolve(repoRoot, `${name}.vbs`);
}
