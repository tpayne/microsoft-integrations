#!/usr/bin/env node
/**
 * Cross-platform build script for the Outlook Communications Assistant add-in.
 * Inlines CSS and JS into dist/public/pane.html (unless --no-inline is passed)
 * and copies manifest, server config, icons, and config.json into dist/.
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const srcDir = path.join(rootDir, "src", "outlook");
const resourcesDir = path.join(srcDir, "resources");
const distDir = path.join(rootDir, "dist");
const distPublicDir = path.join(distDir, "public");
const distConfigDir = path.join(distPublicDir, "config");

const noInline = process.argv.includes("--no-inline");

console.log("Starting build process...");

fs.rmSync(distDir, { recursive: true, force: true });
fs.mkdirSync(distConfigDir, { recursive: true });

const htmlSource = fs.readFileSync(path.join(resourcesDir, "pane.html"), "utf8");
const cssSource = fs.readFileSync(path.join(resourcesDir, "pane.css"), "utf8");
const jsSource = fs.readFileSync(path.join(srcDir, "pane.js"), "utf8");

if (noInline) {
  console.log("Copying un-inlined assets to dist/public...");
  fs.writeFileSync(path.join(distPublicDir, "pane.html"), htmlSource, "utf8");
  fs.writeFileSync(path.join(distPublicDir, "pane.css"), cssSource, "utf8");
  fs.writeFileSync(path.join(distPublicDir, "pane.js"), jsSource, "utf8");
} else {
  console.log("Inlining CSS and JS into dist/public/pane.html...");
  const cssLinkPattern = /<link\s+rel="stylesheet"\s+href="\.\/pane\.css"\s*\/?>/;
  const jsScriptPattern = /<script\s+src="\.\/pane\.js"\s*><\/script>/;

  if (!cssLinkPattern.test(htmlSource)) {
    throw new Error("Could not find stylesheet link './pane.css' in pane.html");
  }
  if (!jsScriptPattern.test(htmlSource)) {
    throw new Error("Could not find script tag './pane.js' in pane.html");
  }

  // Use function replacers so '$' sequences inside CSS/JS are never treated as regex substitutions
  const safeInlineCss = cssSource.replace(/<\/style>/gi, "<\\/style>");
  const safeInlineJs = jsSource.replace(/<\/script>/gi, "<\\/script>");

  const inlinedHtml = htmlSource
    .replace(cssLinkPattern, () => `<style>\n${safeInlineCss}\n</style>`)
    .replace(jsScriptPattern, () => `<script>\n${safeInlineJs}\n</script>`);

  fs.writeFileSync(path.join(distPublicDir, "pane.html"), inlinedHtml, "utf8");
}

console.log("Copying manifest.xml, server.xml, icons, and config.json...");
fs.copyFileSync(path.join(resourcesDir, "manifest.xml"), path.join(distDir, "manifest.xml"));
fs.copyFileSync(path.join(resourcesDir, "server.xml"), path.join(distDir, "server.xml"));
fs.copyFileSync(path.join(resourcesDir, "config.json"), path.join(distConfigDir, "config.json"));

for (const entry of fs.readdirSync(resourcesDir)) {
  if (entry.toLowerCase().endsWith(".png")) {
    fs.copyFileSync(path.join(resourcesDir, entry), path.join(distPublicDir, entry));
  }
}

console.log("Build completed successfully! Output written to dist/.");
