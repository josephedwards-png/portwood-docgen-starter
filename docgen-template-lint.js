#!/usr/bin/env node
/**
 * docgen-template-lint.js
 *
 * Preflight linter for generated Portwood DocGen .docx templates.
 *
 * Scans the document.xml inside a .docx for common Portwood gotchas:
 *   - Unbalanced loop tags ({#X} without matching {/X} or vice versa)
 *   - Image tags ({%X}) that look malformed
 *   - Loop tags that appear split across XML runs (which Portwood may not parse
 *     correctly — usually a sign of inconsistent formatting on the tag)
 *   - Empty merge tags ({})
 *
 * This is a starting set of checks. Extend it as you encounter new patterns
 * worth catching before upload.
 *
 * Usage:
 *   node docgen-template-lint.js <path-to-template.docx>
 *
 * Exit codes:
 *   0 = no issues found
 *   1 = issues found (also printed to stderr)
 *   2 = could not read file
 */

const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

const filePath = process.argv[2];
if (!filePath) {
  console.error('Usage: node docgen-template-lint.js <path-to-template.docx>');
  process.exit(2);
}
if (!fs.existsSync(filePath)) {
  console.error(`File not found: ${filePath}`);
  process.exit(2);
}

// .docx files are zip archives. Extract document.xml to inspect it.
// We rely on `unzip` being available; if not, switch to a JS unzip library.
let documentXml;
try {
  documentXml = execSync(`unzip -p "${filePath}" word/document.xml`, {
    encoding: 'utf8',
    maxBuffer: 50 * 1024 * 1024,
  });
} catch (err) {
  console.error('Could not extract word/document.xml. Is `unzip` installed and is this a valid .docx?');
  console.error(err.message);
  process.exit(2);
}

// For tag-balance checks we want the plain text (with XML tags stripped), not
// the raw XML, because merge tags may be split across multiple <w:t> runs in
// the XML even when they look intact in the rendered document.
const plainText = documentXml
  // strip all XML tags but keep their text content
  .replace(/<[^>]+>/g, '')
  // collapse whitespace
  .replace(/\s+/g, ' ');

const issues = [];

// 1. Balance of loop tags
const openLoops = [...plainText.matchAll(/\{#([A-Za-z0-9_]+)\}/g)].map((m) => m[1]);
const closeLoops = [...plainText.matchAll(/\{\/([A-Za-z0-9_]+)\}/g)].map((m) => m[1]);

const opensByName = countByName(openLoops);
const closesByName = countByName(closeLoops);

for (const name of new Set([...openLoops, ...closeLoops])) {
  const opens = opensByName[name] || 0;
  const closes = closesByName[name] || 0;
  if (opens !== closes) {
    issues.push(
      `Loop tag mismatch for "${name}": ${opens} opening {#${name}} vs ${closes} closing {/${name}}`,
    );
  }
}

// 2. Image tag sanity
const imageTags = [...plainText.matchAll(/\{%([^}]*)\}/g)];
for (const m of imageTags) {
  const inside = m[1];
  if (!inside.trim()) {
    issues.push(`Empty image tag: ${m[0]}`);
  } else if (/[^A-Za-z0-9_.]/.test(inside)) {
    issues.push(`Image tag contains unexpected characters: ${m[0]}`);
  }
}

// 3. Empty merge tags
const emptyTags = plainText.match(/\{\s*\}/g);
if (emptyTags) {
  issues.push(`Found ${emptyTags.length} empty merge tag(s): {}`);
}

// 4. Loop tags split across XML runs (raw XML check)
// If a merge tag's curly braces are interrupted by XML markup, Portwood may
// not recognize it. We look for opening "{" followed by "<" within a short
// window before a closing "}".
const splitTagRegex = /\{[^}<\n]{0,2}<\/w:t>/g;
const splitMatches = documentXml.match(splitTagRegex);
if (splitMatches && splitMatches.length > 0) {
  issues.push(
    `Possibly ${splitMatches.length} merge tag(s) split across formatting runs. ` +
      `If any tag has inconsistent bold/italic/font formatting within its braces, ` +
      `Portwood may not recognize it.`,
  );
}

// Summary
if (issues.length === 0) {
  console.log(`OK: ${path.basename(filePath)} — no issues detected.`);
  console.log(`  Loops found: ${[...new Set(openLoops)].length}`);
  console.log(`  Image tags found: ${imageTags.length}`);
  process.exit(0);
} else {
  console.error(`Issues in ${path.basename(filePath)}:`);
  for (const issue of issues) console.error(`  - ${issue}`);
  process.exit(1);
}

function countByName(arr) {
  const out = {};
  for (const n of arr) out[n] = (out[n] || 0) + 1;
  return out;
}
