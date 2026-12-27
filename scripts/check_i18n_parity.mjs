import fs from "node:fs";
import vm from "node:vm";

const path = "crates/cleargrid-studio/ui/i18n.js";
const code = fs.readFileSync(path, "utf8");
const ctx = { window: {}, document: { documentElement: {} } };
vm.runInNewContext(code, ctx);
const dicts = ctx.window.CG_I18N?.DICTS;
if (!dicts || !dicts.en) {
  console.error("ERROR: CG_I18N.DICTS.en not found");
  process.exit(1);
}
const enKeys = Object.keys(dicts.en);
let failed = false;
console.log(`Reference locale en: ${enKeys.length} keys`);
for (const lang of Object.keys(dicts)) {
  const keys = Object.keys(dicts[lang]);
  const missing = enKeys.filter((k) => !(k in dicts[lang]));
  const extra = keys.filter((k) => !(k in dicts.en));
  const ok = missing.length === 0 && extra.length === 0;
  console.log(`  ${lang}: ${keys.length}/${enKeys.length} keys (missing=${missing.length}, extra=${extra.length}) ${ok ? "OK" : "FAIL"}`);
  if (!ok) {
    if (missing.length) console.error(`    missing: ${missing.slice(0, 10).join(", ")}${missing.length > 10 ? "..." : ""}`);
    if (extra.length) console.error(`    extra: ${extra.slice(0, 10).join(", ")}${extra.length > 10 ? "..." : ""}`);
    failed = true;
  }
}
if (failed) process.exit(1);
