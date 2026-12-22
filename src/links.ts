import { randomBytes } from "node:crypto";

// Temporary download links. Files are held in memory only (never on disk) and
// dropped after the first complete download or when the link expires.
export type StoredFile = { filename: string; content: Buffer; expiresAt: number };

export class LinkStore {
  private files = new Map<string, StoredFile>();
  constructor(private ttlMs: number, private maxTotalBytes: number) {
    setInterval(() => this.sweep(), 60_000).unref();
  }

  private sweep() {
    const now = Date.now();
    for (const [t, f] of this.files) if (f.expiresAt <= now) this.files.delete(t);
  }

  /** Stores all the files or none: throws when they do not fit. */
  addAll(list: { filename: string; content: Buffer }[]): { token: string; expiresAt: number }[] {
    this.sweep();
    let total = 0;
    for (const f of this.files.values()) total += f.content.length;
    for (const f of list) total += f.content.length;
    if (total > this.maxTotalBytes) {
      throw new Error("Too many pending downloads in memory: download the links already issued or wait for them to expire, then retry (or ask for one attachment at a time)");
    }
    const expiresAt = Date.now() + this.ttlMs;
    return list.map((f) => {
      const token = randomBytes(32).toString("hex");
      this.files.set(token, { ...f, expiresAt });
      return { token, expiresAt };
    });
  }

  get(token: string): StoredFile | undefined {
    this.sweep();
    return this.files.get(token);
  }

  remove(token: string) {
    this.files.delete(token);
  }
}

/** Sender-controlled names must be safe as a file name and inside a quoted shell argument. */
export function safeFilename(name: string | undefined, index: number): string {
  const clean = (name || "")
    .normalize("NFKD")
    .replace(/[^A-Za-z0-9._ -]+/g, "_")
    .replace(/^[.\s-]+/, "")
    .trim();
  if (!clean) return `attachment-${index}`;
  if (clean.length <= 150) return clean;
  const ext = clean.match(/\.[A-Za-z0-9]{1,8}$/)?.[0] ?? "";
  return clean.slice(0, 150 - ext.length) + ext;
}
