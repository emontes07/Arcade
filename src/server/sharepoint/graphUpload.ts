import { getAccessToken } from "./graphAuth";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const SIMPLE_UPLOAD_LIMIT_BYTES = 4 * 1024 * 1024;
const UPLOAD_SESSION_CHUNK_BYTES = 4 * 1024 * 1024;

type UploadArgs = {
  driveId: string;
  siteId: string;
  path: string;
  fileName: string;
  buffer: Buffer;
};

type UploadResult = {
  webUrl: string;
  size: number;
};

type UploadFailure = Error & {
  status?: number;
  path?: string;
  graphCode?: string;
  graphMessage?: string;
  responseBody?: unknown;
};

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function sanitizeSegment(value: string): string {
  return value
    .trim()
    .replace(/[\\/:*?"<>|]+/g, "-")
    .replace(/[#+%?]/g, "-")
    .replace(/\s+/g, " ")
    .replace(/\.+/g, ".")
    .replace(/^-+|-+$/g, "");
}

function sanitizePath(value: string): string {
  return value
    .split("/")
    .map((segment) => sanitizeSegment(segment))
    .filter(Boolean)
    .join("/");
}

function sanitizeFileName(value: string): string {
  const sanitized = sanitizeSegment(value || "");
  return sanitized || `file-${Date.now()}`;
}

function encodePathSegments(value: string): string {
  return value
    .split("/")
    .map((segment) => segment.trim())
    .filter(Boolean)
    .map((segment) => encodeURIComponent(segment))
    .join("/");
}

function createUploadError(
  status: number,
  path: string,
  responseBody: unknown,
  graphCode = "",
  graphMessage = ""
): UploadFailure {
  const message = `Graph upload failed (${status}) for ${path}${graphCode ? ` [${graphCode}]` : ""}: ${graphMessage || "Unknown error"}`;
  const error = new Error(message) as UploadFailure;
  error.status = status;
  error.path = path;
  error.graphCode = graphCode || undefined;
  error.graphMessage = graphMessage || undefined;
  error.responseBody = responseBody;
  return error;
}

async function parseResponseBody(response: Response): Promise<unknown> {
  const raw = await response.text();
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch {
    return raw;
  }
}

function readGraphErrorParts(payload: unknown): { code: string; message: string } {
  if (!payload || typeof payload !== "object" || Array.isArray(payload) || !("error" in payload)) {
    return { code: "", message: typeof payload === "string" ? payload : "" };
  }

  const errorPayload = (payload as { error?: { code?: unknown; message?: unknown } }).error;
  const code = typeof errorPayload?.code === "string" ? errorPayload.code : "";
  const message = typeof errorPayload?.message === "string" ? errorPayload.message : "";
  return { code, message };
}

function normalizeUploadArgs(args: UploadArgs): {
  driveId: string;
  siteId: string;
  path: string;
  fileName: string;
  buffer: Buffer;
  encodedPath: string;
} {
  const driveId = toText(args.driveId);
  const siteId = toText(args.siteId);
  const pathValue = sanitizePath(args.path);
  const fileName = sanitizeFileName(args.fileName);
  const buffer = args.buffer;

  if (!driveId) throw new Error("driveId is required");
  if (!siteId) throw new Error("siteId is required");
  if (!pathValue) throw new Error("path is required");
  if (!fileName) throw new Error("fileName is required");
  if (!Buffer.isBuffer(buffer) || buffer.length === 0) throw new Error("buffer is required");

  const encodedPath = encodePathSegments(`${pathValue}/${fileName}`);

  return {
    driveId,
    siteId,
    path: pathValue,
    fileName,
    buffer,
    encodedPath,
  };
}

export async function graphUploadSimple(args: UploadArgs): Promise<UploadResult> {
  const normalized = normalizeUploadArgs(args);
  const token = await getAccessToken();
  const requestPath = `/sites/${normalized.siteId}/drives/${normalized.driveId}/root:/${normalized.encodedPath}:/content`;
  const requestUrl = `${GRAPH_BASE_URL}${requestPath}`;

  const response = await fetch(requestUrl, {
    method: "PUT",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/octet-stream",
    },
    body: new Uint8Array(normalized.buffer),
  });

  const payload = await parseResponseBody(response);
  if (!response.ok) {
    const parts = readGraphErrorParts(payload);
    throw createUploadError(response.status, requestPath, payload, parts.code, parts.message);
  }

  const webUrl = toText((payload as { webUrl?: unknown } | null)?.webUrl);
  const size = Number((payload as { size?: unknown } | null)?.size);
  if (!webUrl) {
    throw new Error("Graph upload succeeded but webUrl is missing in response");
  }
  return {
    webUrl,
    size: Number.isFinite(size) ? Math.max(0, Math.round(size)) : normalized.buffer.length,
  };
}

export async function graphUploadSession(args: UploadArgs): Promise<UploadResult> {
  const normalized = normalizeUploadArgs(args);
  const token = await getAccessToken();
  const createPath = `/sites/${normalized.siteId}/drives/${normalized.driveId}/root:/${normalized.encodedPath}:/createUploadSession`;
  const createUrl = `${GRAPH_BASE_URL}${createPath}`;

  const createResponse = await fetch(createUrl, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      item: {
        "@microsoft.graph.conflictBehavior": "replace",
        name: normalized.fileName,
      },
    }),
  });

  const createPayload = await parseResponseBody(createResponse);
  if (!createResponse.ok) {
    const parts = readGraphErrorParts(createPayload);
    throw createUploadError(createResponse.status, createPath, createPayload, parts.code, parts.message);
  }

  const uploadUrl = toText((createPayload as { uploadUrl?: unknown } | null)?.uploadUrl);
  if (!uploadUrl) {
    throw new Error("Graph upload session response is missing uploadUrl");
  }

  const totalBytes = normalized.buffer.length;
  let start = 0;
  while (start < totalBytes) {
    const end = Math.min(start + UPLOAD_SESSION_CHUNK_BYTES, totalBytes) - 1;
    const chunk = normalized.buffer.subarray(start, end + 1);

    const chunkResponse = await fetch(uploadUrl, {
      method: "PUT",
      headers: {
        "Content-Length": String(chunk.length),
        "Content-Range": `bytes ${start}-${end}/${totalBytes}`,
      },
      body: new Uint8Array(chunk),
    });

    const chunkPayload = await parseResponseBody(chunkResponse);
    if (chunkResponse.status === 202) {
      start = end + 1;
      continue;
    }

    if (!chunkResponse.ok) {
      const parts = readGraphErrorParts(chunkPayload);
      throw createUploadError(
        chunkResponse.status,
        `${createPath} (session chunk ${start}-${end})`,
        chunkPayload,
        parts.code,
        parts.message
      );
    }

    const finalWebUrl = toText((chunkPayload as { webUrl?: unknown } | null)?.webUrl);
    const finalSize = Number((chunkPayload as { size?: unknown } | null)?.size);
    return {
      webUrl: finalWebUrl,
      size: Number.isFinite(finalSize) ? Math.max(0, Math.round(finalSize)) : totalBytes,
    };
  }

  // Session uploads should return a final item payload in the loop.
  throw new Error("Graph upload session did not return final file metadata");
}

export async function graphUploadAuto(args: UploadArgs): Promise<UploadResult> {
  const normalized = normalizeUploadArgs(args);
  if (normalized.buffer.length <= SIMPLE_UPLOAD_LIMIT_BYTES) {
    return graphUploadSimple(normalized);
  }
  return graphUploadSession(normalized);
}
