import chalk from "chalk";
import Table from "cli-table3";

export interface FormatOptions {
  json?: boolean;
}

// Output data as JSON or formatted table
export function outputTable(
  headers: string[],
  rows: string[][],
  opts: FormatOptions = {}
): void {
  if (opts.json) {
    const objects = rows.map((row) =>
      Object.fromEntries(headers.map((h, i) => [h, row[i]]))
    );
    console.log(JSON.stringify(objects, null, 2));
    return;
  }

  const table = new Table({
    head: headers.map((h) => chalk.cyan.bold(h)),
    style: { head: [], border: [] },
    wordWrap: true,
  });

  rows.forEach((row) => table.push(row));
  console.log(table.toString());
}

// Output a single object as key-value pairs
export function outputObject(
  data: Record<string, unknown>,
  opts: FormatOptions = {}
): void {
  if (opts.json) {
    console.log(JSON.stringify(data, null, 2));
    return;
  }

  const maxKeyLen = Math.max(...Object.keys(data).map((k) => k.length));
  for (const [key, value] of Object.entries(data)) {
    const label = chalk.cyan(key.padEnd(maxKeyLen));
    console.log(`  ${label}  ${value}`);
  }
}

// Truncate string for table display
export function truncate(str: string, len: number = 50): string {
  if (!str) return "";
  const clean = str.replace(/\n/g, " ").trim();
  return clean.length > len ? clean.slice(0, len - 1) + "..." : clean;
}

// Format a date string for display
export function formatDate(iso: string): string {
  if (!iso) return "";
  const d = new Date(iso);
  const now = new Date();
  const isToday =
    d.getDate() === now.getDate() &&
    d.getMonth() === now.getMonth() &&
    d.getFullYear() === now.getFullYear();

  if (isToday) {
    return d.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit" });
  }
  return d.toLocaleDateString(undefined, {
    month: "short",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

// Strip HTML tags from Graph API responses
export function stripHtml(html: string): string {
  if (!html) return "";
  return html
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .trim();
}

// Success/error/warning output
export function success(msg: string): void {
  console.log(chalk.green("✓"), msg);
}

export function error(msg: string): void {
  console.error(chalk.red("✗"), msg);
}

export function warn(msg: string): void {
  console.log(chalk.yellow("!"), msg);
}

export function info(msg: string): void {
  console.log(chalk.dim("i"), msg);
}
