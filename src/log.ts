const debugEnabled = /^(1|true|yes)$/i.test(process.env.OUTLOOKLIVEMCP_DEBUG ?? "");

function format(args: unknown[]): string {
  return args
    .map((value) => {
      if (typeof value === "string") return value;
      try {
        return JSON.stringify(value);
      } catch {
        return String(value);
      }
    })
    .join(" ");
}

export const log = {
  debug(...args: unknown[]): void {
    if (debugEnabled) console.error("[outlooklivemcp:debug]", format(args));
  },
  info(...args: unknown[]): void {
    console.error("[outlooklivemcp]", format(args));
  },
  warn(...args: unknown[]): void {
    console.error("[outlooklivemcp:warn]", format(args));
  },
  error(...args: unknown[]): void {
    console.error("[outlooklivemcp:error]", format(args));
  },
};
