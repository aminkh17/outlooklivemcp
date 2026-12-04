import { getAccessToken } from "./auth.js";
import type { AccountConfig, Config } from "./config.js";

const BASE = "https://graph.microsoft.com/v1.0";
const MAX_RETRIES = 3;

export type Query = Record<string, string | number | boolean | undefined>;

export class GraphError extends Error {
  constructor(
    public readonly status: number,
    public readonly code: string | undefined,
    message: string,
    public readonly body?: unknown,
  ) {
    super(message);
    this.name = "GraphError";
  }
}

type GraphErrorBody = {
  error?: {
    code?: string;
    message?: string;
    innererror?: { message?: string };
  };
};

function buildUrl(path: string, query?: Query): string {
  const base = path.startsWith("http")
    ? path
    : `${BASE}${path.startsWith("/") ? path : `/${path}`}`;
  const url = new URL(base);
  if (query) {
    for (const [key, value] of Object.entries(query)) {
      if (value === undefined) continue;
      url.searchParams.set(key, String(value));
    }
  }
  return url.toString();
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export class Graph {
  constructor(
    private readonly config: Config,
    private readonly account: AccountConfig,
  ) {}

  private async send(
    method: string,
    url: string,
    body: unknown | undefined,
    forceRefresh: boolean,
  ): Promise<Response> {
    const token = await getAccessToken(this.config, this.account, forceRefresh);
    const headers: Record<string, string> = {
      authorization: `Bearer ${token}`,
      accept: "application/json",
    };
    if (body !== undefined) headers["content-type"] = "application/json";
    return fetch(url, {
      method,
      headers,
      body: body === undefined ? undefined : JSON.stringify(body),
    });
  }

  async request<T = unknown>(
    method: string,
    path: string,
    options: { query?: Query; body?: unknown } = {},
  ): Promise<T> {
    const url = buildUrl(path, options.query);
    let refreshed = false;
    let attempt = 0;

    for (;;) {
      const response = await this.send(method, url, options.body, refreshed);

      if (response.status === 401 && !refreshed) {
        refreshed = true;
        continue;
      }

      if ((response.status === 429 || response.status === 503) && attempt < MAX_RETRIES) {
        attempt += 1;
        const retryAfter = Number(response.headers.get("retry-after") ?? "1");
        const waitMs = Number.isFinite(retryAfter) ? Math.min(retryAfter, 30) * 1000 : 1000;
        await sleep(waitMs);
        continue;
      }

      if (response.status === 204) {
        return undefined as T;
      }

      const text = await response.text();
      const parsed = text.length > 0 ? safeJson(text) : undefined;

      if (!response.ok) {
        const err = (parsed as GraphErrorBody | undefined)?.error;
        const detail =
          err?.innererror?.message ?? err?.message ?? text.slice(0, 500) ?? response.statusText;
        throw new GraphError(
          response.status,
          err?.code,
          `Graph ${method} ${path} failed (${response.status}): ${detail}`,
          parsed,
        );
      }

      return parsed as T;
    }
  }

  get<T = unknown>(path: string, query?: Query): Promise<T> {
    return this.request<T>("GET", path, { query });
  }

  post<T = unknown>(path: string, body?: unknown, query?: Query): Promise<T> {
    return this.request<T>("POST", path, { body, query });
  }

  patch<T = unknown>(path: string, body: unknown): Promise<T> {
    return this.request<T>("PATCH", path, { body });
  }

  delete<T = unknown>(path: string): Promise<T> {
    return this.request<T>("DELETE", path);
  }

  /**
   * Follows @odata.nextLink until `max` items are collected or pages run out.
   * Returns the items plus a flag telling the caller the result was truncated.
   */
  async paginate<T>(
    path: string,
    query: Query | undefined,
    max: number,
  ): Promise<{ items: T[]; truncated: boolean }> {
    const items: T[] = [];
    let next: string | undefined = buildUrl(path, query);

    while (next && items.length < max) {
      const page: { value?: T[]; "@odata.nextLink"?: string } = await this.request(
        "GET",
        next,
      );
      const batch = page.value ?? [];
      items.push(...batch);
      next = page["@odata.nextLink"];
      if (batch.length === 0) break;
    }

    return { items: items.slice(0, max), truncated: Boolean(next) || items.length > max };
  }
}

function safeJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}
