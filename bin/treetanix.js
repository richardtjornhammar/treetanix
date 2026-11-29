#!/usr/bin/env node

import { spawn } from "node:child_process";
import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const __dirname = dirname(fileURLToPath(import.meta.url));
const distDir = join(__dirname, "..", "dist");

if (!existsSync(distDir)) {
  console.error(
    "\n  Fel: dist/ saknas. Kör 'npm run build' först, eller installera om paketet.\n"
  );
  process.exit(1);
}

const port = process.env.PORT || "4173";

console.log(`\n  Treetanix startar på http://localhost:${port}\n`);
console.log("  Tryck Ctrl+C för att stoppa.\n");

const serve = process.platform === "win32"
  ? spawn(
      "cmd.exe",
      ["/d", "/c", "npx.cmd", "serve", distDir, "-l", port, "-s"],
      { stdio: "inherit" }
    )
  : spawn(
      "npx",
      ["serve", distDir, "-l", port, "-s"],
      { stdio: "inherit" }
    );

serve.on("error", (err) => {
  console.error("\n  Kunde inte starta servern:", err.message, "\n");
  process.exit(1);
});

serve.on("exit", (code) => process.exit(code ?? 0));
