import { getAccessToken } from "./graphAuth";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";

export type GraphError = Error & {
  status?: number;
  responseBody?: unknown;
};

function createGraphError(message: string, status?: number, responseBody?: unknown): GraphError {
  const error = new Error(message) as GraphError;
  if (typeof status === "number") {
    error.status = status;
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

  const response = await fetch(requestUrl, {
    method: options?.method || "GET",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${token}`,
      ...(options?.headers || {}),
    },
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
    const message =
      parsed && typeof parsed === "object" && parsed !== null && "error" in parsed
        ? JSON.stringify((parsed as { error?: unknown }).error)
        : typeof parsed === "string"
          ? parsed
          : "Graph request failed";
    throw createGraphError(`Graph request failed (${response.status}) for ${path}: ${message}`, response.status, parsed);
  }

  return parsed;
}
