#!/usr/bin/env node
import { runCli } from '../src/cli.mjs';

runCli(process.argv.slice(2)).catch((err) => {
  console.error(
    JSON.stringify(
      { error: err instanceof Error ? err.message : String(err) },
      null,
      2
    )
  );
  process.exit(1);
});
