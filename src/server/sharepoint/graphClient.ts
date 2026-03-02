import { getAccessToken } from "./graphAuth";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";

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

  const response = await fetch(requestUrl, {
    method: options?.method || "GET",
    headers,
    body: options?.body,
  });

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
