import { getAccessToken } from "./graphAuth";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const RETRYABLE_STATUS_CODES = new Set([429, 500, 502, 503, 504]);
const MAX_RETRY_ATTEMPTS = 5;

export type GraphError = Error & {
  status?: number;
  path?: string;
  graphCode?: string;
  graphMessage?: string;
  responseBody?: unknown;
};

function createGraphError(
  message: string,
  status?: number,
  responseBody?: unknown,
  path?: string,
  graphCode?: string,
  graphMessage?: string
): GraphError {
  const error = new Error(message) as GraphError;
  if (typeof status === "number") {
    error.status = status;
  }
  if (typeof path === "string" && path) {
    error.path = path;
  }
  if (typeof graphCode === "string" && graphCode) {
    error.graphCode = graphCode;
  }
  if (typeof graphMessage === "string" && graphMessage) {
    error.graphMessage = graphMessage;
  }
  if (typeof responseBody !== "undefined") {
    error.responseBody = responseBody;
  }
  return error;
}

export async function graphFetch(
  path: string,
  options?: {
    method?: string;
    headers?: Record<string, string>;
    body?: BodyInit | null;
  }
): Promise<unknown> {
  const token = await getAccessToken();
  const requestUrl = `${GRAPH_BASE_URL}${path.startsWith("/") ? path : `/${path}`}`;
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    ...(options?.headers || {}),
  };
  const hasContentTypeHeader = Object.keys(headers).some((key) => key.toLowerCase() === "content-type");
  if (!hasContentTypeHeader && typeof options?.body === "string") {
    headers["Content-Type"] = "application/json";
  }

  const method = options?.method || "GET";

  const getRetryDelayMs = (response: Response, attempt: number): number => {
    const retryAfter = response.headers.get("retry-after");
    if (retryAfter) {
      const asSeconds = Number.parseInt(retryAfter, 10);
      if (Number.isFinite(asSeconds) && asSeconds > 0) {
        return asSeconds * 1000;
      }
      const asDate = Date.parse(retryAfter);
      if (Number.isFinite(asDate)) {
        const delta = asDate - Date.now();
        if (delta > 0) return delta;
      }
    }
    const base = 700 * (2 ** attempt);
    const jitter = Math.floor(Math.random() * 250);
    return Math.min(base + jitter, 10000);
  };

  const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

  let response: Response | null = null;
  for (let attempt = 0; attempt <= MAX_RETRY_ATTEMPTS; attempt += 1) {
    try {
      response = await fetch(requestUrl, {
        method,
        headers,
        body: options?.body,
      });
    } catch (error) {
      if (attempt >= MAX_RETRY_ATTEMPTS) {
        throw error;
      }
      await sleep(300 * (2 ** attempt) + Math.floor(Math.random() * 200));
      continue;
    }

    if (!RETRYABLE_STATUS_CODES.has(response.status) || attempt >= MAX_RETRY_ATTEMPTS) {
      break;
    }

    const delayMs = getRetryDelayMs(response, attempt);
    // eslint-disable-next-line no-console
    console.warn("[sharepoint-graph] Transient failure, retrying request", {
      status: response.status,
      path,
      attempt: attempt + 1,
      maxAttempts: MAX_RETRY_ATTEMPTS + 1,
      delayMs,
    });
    await sleep(delayMs);
  }

  if (!response) {
    throw createGraphError(`Graph request failed for ${path}: no response`);
  }

  if (response.status === 204) {
    return null;
  }

  const raw = await response.text();
  let parsed: unknown = null;
  try {
    parsed = raw ? JSON.parse(raw) : null;
  } catch {
    parsed = raw;
  }

  if (!response.ok) {
    // eslint-disable-next-line no-console
    console.error("[sharepoint-graph] Request failed", {
      status: response.status,
      path,
      responseBody: parsed,
    });

    let graphCode = "";
    let graphMessage = "";
    if (parsed && typeof parsed === "object" && parsed !== null && "error" in parsed) {
      const errorPayload = (parsed as { error?: { code?: unknown; message?: unknown } }).error;
      graphCode = typeof errorPayload?.code === "string" ? errorPayload.code : "";
      graphMessage = typeof errorPayload?.message === "string" ? errorPayload.message : "";
    }
    if (!graphMessage && typeof parsed === "string") {
      graphMessage = parsed;
    }
    const composed = graphMessage || "Graph request failed";
    const message = `Graph request failed (${response.status}) for ${path}${graphCode ? ` [${graphCode}]` : ""}: ${composed}`;
    throw createGraphError(message, response.status, parsed, path, graphCode, graphMessage);
  }

  return parsed;
}
