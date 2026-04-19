import chalk from "chalk";

// Wraps command handlers with consistent error handling
// In JSON mode, errors are emitted as { error, code } to stdout
// In human mode, errors go to stderr with formatting
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function handleError(fn: (...args: any[]) => Promise<void>) {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  return async (...args: any[]) => {
    try {
      await fn(...args);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      const code = extractGraphErrorCode(err);

      // Check if parent command has --json flag
      const opts = args[args.length - 1];
      const isJson =
        opts && typeof opts === "object" && "json" in opts && (opts as Record<string, unknown>).json;

      if (isJson) {
        console.log(JSON.stringify({ error: message, code }, null, 2));
      } else {
        console.error(chalk.red("✗"), message);
        if (code && code !== message) {
          console.error(chalk.dim(`  Code: ${code}`));
        }
      }
      process.exitCode = 1;
    }
  };
}

function extractGraphErrorCode(err: unknown): string | undefined {
  if (err && typeof err === "object" && "code" in err) {
    return (err as { code: string }).code;
  }
  if (err && typeof err === "object" && "statusCode" in err) {
    return String((err as { statusCode: number }).statusCode);
  }
  return undefined;
}
