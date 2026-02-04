#!/usr/bin/env node
const fs = require('fs');
const path = require('path');
const { excelToJson } = require('../dist/index');

// Input folder: project root / input (place .xlsx files here)
const INPUT_DIR = path.join(__dirname, '..', 'input');

function parseArgs() {
  const args = process.argv.slice(2);
  let inputPath = null;
  let outputPath = null;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--output' || args[i] === '-o') {
      outputPath = args[i + 1];
      i++;
    } else if (!args[i].startsWith('-')) {
      inputPath = args[i];
    }
  }

  return { inputPath, outputPath };
}

async function main() {
  const { inputPath, outputPath } = parseArgs();

  if (!inputPath) {
    console.error('Usage: node test/excel-to-json-cli.js <file.xlsx> [--output <path-to-output.json>]');
    console.error('  Place .xlsx files in the input/ folder, then pass filename (e.g. report.xlsx) or path (e.g. input/report.xlsx).');
    process.exit(1);
  }

  // If only a filename (no path), look in input/ folder
  const hasPath = inputPath.includes(path.sep) || inputPath.startsWith('.');
  const resolved = hasPath ? path.resolve(inputPath) : path.join(INPUT_DIR, inputPath);

  if (!fs.existsSync(resolved)) {
    console.error('Error: File not found:', resolved);
    if (!hasPath) console.error('  (Searched in input folder:', INPUT_DIR + ')');
    process.exit(1);
  }

  const ext = path.extname(resolved).toLowerCase();
  if (ext !== '.xlsx') {
    console.error('Error: Expected .xlsx file. Got:', ext || '(no extension)');
    process.exit(1);
  }

  try {
    const config = await excelToJson(resolved);
    const json = JSON.stringify(config, null, 2);

    if (outputPath) {
      const outResolved = path.resolve(outputPath);
      const dir = path.dirname(outResolved);
      if (dir && dir !== '.') fs.mkdirSync(dir, { recursive: true });
      fs.writeFileSync(outResolved, json, 'utf8');
      console.error('Written to', outResolved);
    } else {
      console.log(json);
    }
  } catch (err) {
    console.error('Error reading Excel file:', err.message);
    process.exit(1);
  }
}

main();
