#!/usr/bin/env node
/**
 * spec2json.mjs — 把技能里的声明式 spec.mjs / spec_*.mjs 求值成 JSON。
 *
 * 用法: node spec2json.mjs <spec.mjs> <out.json>
 * 供 build_xlsx.py（openpyxl 构建器）在没有 WorkBuddy editor_sdk 的环境里使用。
 */
import { writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { pathToFileURL } from "node:url";

const [specPath, outPath] = process.argv.slice(2);
if (!specPath || !outPath) {
  console.error("用法: node spec2json.mjs <spec.mjs> <out.json>");
  process.exit(1);
}
const mod = await import(pathToFileURL(resolve(specPath)).href);
const spec = mod.default;
if (!spec || typeof spec !== "object") {
  console.error("spec.mjs 没有 export default 对象");
  process.exit(1);
}
writeFileSync(outPath, JSON.stringify(spec), "utf8");
