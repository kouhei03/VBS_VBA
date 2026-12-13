#!/usr/bin/env node

const fs = require("node:fs");
const path = require("node:path");

function decodeEntities(value) {
  return value
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function parseXml(source) {
  const nodes = [];
  const stack = [];
  const tokenPattern = /<\?[^>]*\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>]*>|<[^>]+>/g;
  let match;

  while ((match = tokenPattern.exec(source)) !== null) {
    const token = match[0];
    const textBefore = source.slice(
      (parseXml.lastIndex || 0),
      match.index
    );
    if (textBefore.trim()) {
      const parent = stack.at(-1);
      if (parent) {
        parent.text = (parent.text || "") + textBefore.trim();
      }
    }
    parseXml.lastIndex = tokenPattern.lastIndex;

    if (token.startsWith("<?") || token.startsWith("<!--") || token.startsWith("<!DOCTYPE")) {
      continue;
    }
    if (token.startsWith("</")) {
      if (stack.length > 0) {
        nodes.push(stack.pop());
      }
      continue;
    }

    const closing = token.endsWith("/>");
    const inner = token.slice(1, closing ? -2 : -1).trim();
    const pieces = inner.match(/(?:[^\s"'=]+|"(?:[^"]*)"|'(?:[^'])*')+/g) || [];
    const rawTag = pieces.shift();
    const tag = (rawTag || "unknown").split(":").pop();
    const attributes = {};
    for (const piece of pieces) {
      const equal = piece.indexOf("=");
      if (equal > 0) {
        const name = piece.slice(0, equal).trim();
        const value = piece.slice(equal + 1).trim().replace(/^["']|["']$/g, "");
        attributes[name.split(":").pop()] = decodeEntities(value);
      }
    }

    const node = { tag, attributes };
    const parent = stack.at(-1);
    if (parent) {
      if (!parent.children) parent.children = [];
      parent.children.push(node);
    } else {
      nodes.push(node);
    }
    if (!closing) stack.push(node);
  }

  parseXml.lastIndex = 0;
  return nodes[0] || null;
}

function findXmlFiles(directory) {
  const found = [];
  for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
    const fullPath = path.join(directory, entry.name);
    if (entry.isDirectory()) {
      found.push(...findXmlFiles(fullPath));
    } else if (entry.isFile() && (entry.name === "item.xml" || entry.name === "rss.xml")) {
      found.push(fullPath);
    }
  }
  return found.sort();
}

const category = __dirname;
const targets = process.argv.slice(2).length
  ? process.argv.slice(2).map((file) => path.resolve(file))
  : findXmlFiles(category);

const documents = [];
const failures = [];

for (const target of targets) {
  try {
    const source = fs.readFileSync(target, "utf8");
    documents.push({ file: target, root: parseXml(source) });
  } catch (error) {
    failures.push({ file: target, error: error.message });
  }
}

console.log(JSON.stringify({
  documents,
  failures,
  documentCount: documents.length,
}, null, 2));

if (failures.length) process.exitCode = 1;
