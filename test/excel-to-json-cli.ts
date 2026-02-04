#!/usr/bin/env node
/**
 * CLI: convert .xlsx file to Lambda-compatible JSON config.
 * Run after build: npm run build && npx ts-node test/excel-to-json-cli.ts <file.xlsx> [--output path.json]
 */

import fs from 'fs';
import path from 'path';
import { excelToJson } from '../dist/index';
import type { WorkbookConfig } from '../src/types';

const INPUT_DIR = path.join(__dirname, '..', 'input');

function parseArgs(): { inputPath: string | null; outputPath: string | null } {
  const args = process.argv.slice(2);
  let inputPath: string | null = null;
  let outputPath: string | null = null;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--output' || args[i] === '-o') {
      outputPath = args[i + 1] ?? null;
      i++;
    } else if (!args[i].startsWith('-')) {
      inputPath = args[i];
    }
  }

  return { inputPath, outputPath };
}

async function main(): Promise<void> {
  const { inputPath, outputPath } = parseArgs();

  if (!inputPath) {
    console.error('Usage: npx ts-node test/excel-to-json-cli.ts <file.xlsx> [--output <path-to-output.json>]');
    console.error('  Place .xlsx files in the input/ folder, then pass filename (e.g. report.xlsx) or path.');
    process.exit(1);
  }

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
    const config: WorkbookConfig = await excelToJson(resolved);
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
    console.error('Error reading Excel file:', (err as Error).message);
    process.exit(1);
  }
}

main();
