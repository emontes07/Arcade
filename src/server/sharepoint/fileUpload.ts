import path from "path";

import { graphUploadAuto } from "./graphUpload";
import { GraphError, graphFetch } from "./graphClient";

type UploadFileArgs = {
  siteId: string;
  driveId: string;
  folderPath: string;
  fileName: string;
  buffer: Buffer;
};

function toText(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function encodePathSegments(value: string): string {
  return value
    .split("/")
    .map((segment) => segment.trim())
    .filter(Boolean)
    .map((segment) => encodeURIComponent(segment))
    .join("/");
}

function cleanPathSegments(value: string): string[] {
  return value
    .split("/")
    .map((segment) => segment.trim())
    .filter(Boolean)
    .map((segment) => segment.replace(/[\\/:*?"<>|#+%?]+/g, "-"))
    .map((segment) => segment.replace(/\.+/g, "."))
    .filter(Boolean);
}

function normalizeFileName(originalName: string): string {
  const baseName = path.basename(originalName || "").trim();
  const cleaned = baseName.replace(/[\\/:*?"<>|#+%?]+/g, "-").replace(/\s+/g, " ").trim();
  return cleaned || `file-${Date.now()}`;
}

function isNotFound(error: unknown): boolean {
  const graphError = error as GraphError | undefined;
  return !!graphError && graphError.status === 404;
}

function isConflict(error: unknown): boolean {
  const graphError = error as GraphError | undefined;
  return !!graphError && graphError.status === 409;
}

function isTransient(error: unknown): boolean {
  const graphError = error as GraphError | undefined;
  if (graphError && typeof graphError.status === "number") {
    return graphError.status === 429
      || graphError.status === 500
      || graphError.status === 502
      || graphError.status === 503
      || graphError.status === 504;
  }
  return false;
}

async function sleep(ms: number): Promise<void> {
  await new Promise((resolve) => setTimeout(resolve, ms));
}

async function ensureFolder(siteId: string, driveId: string, folderPath: string): Promise<void> {
  const segments = cleanPathSegments(folderPath);
  if (segments.length === 0) return;

  let currentPath = "";
  for (const segment of segments) {
    const nextPath = currentPath ? `${currentPath}/${segment}` : segment;
    const encodedNextPath = encodePathSegments(nextPath);

    let exists = false;
    for (let attempt = 1; attempt <= 4; attempt += 1) {
      try {
        await graphFetch(`/sites/${siteId}/drives/${driveId}/root:/${encodedNextPath}:/?$select=id,name`);
        exists = true;
        break;
      } catch (error) {
        if (isNotFound(error)) {
          break;
        }
        if (!isTransient(error) || attempt === 4) throw error;
        await sleep(250 * (2 ** (attempt - 1)));
      }
    }

    if (exists) {
      currentPath = nextPath;
      continue;
    }

    const encodedCurrentPath = encodePathSegments(currentPath);
    const createPath = encodedCurrentPath
      ? `/sites/${siteId}/drives/${driveId}/root:/${encodedCurrentPath}:/children`
      : `/sites/${siteId}/drives/${driveId}/root/children`;

    let created = false;
    for (let attempt = 1; attempt <= 5; attempt += 1) {
      try {
        await graphFetch(createPath, {
          method: "POST",
          body: JSON.stringify({
            name: segment,
            folder: {},
            "@microsoft.graph.conflictBehavior": "replace",
          }),
        });
        created = true;
        break;
      } catch (error) {
        if (isConflict(error)) {
          created = true;
          break;
        }
        if (isNotFound(error) || isTransient(error)) {
          if (attempt === 5) throw error;
          await sleep(300 * (2 ** (attempt - 1)));
          continue;
        }
        throw error;
      }
    }

    if (!created) {
      throw new Error(`Could not ensure SharePoint folder segment "${segment}" in path "${folderPath}".`);
    }
    currentPath = nextPath;
  }
}

export async function uploadFileToLibrary(args: UploadFileArgs): Promise<string> {
  const folderPath = cleanPathSegments(args.folderPath).join("/");
  const fileName = normalizeFileName(args.fileName);
  const buffer = args.buffer;

  if (!folderPath) {
    throw new Error("uploadFileToLibrary requires folderPath");
  }
  if (!fileName) {
    throw new Error("uploadFileToLibrary requires fileName");
  }
  if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
    throw new Error("uploadFileToLibrary requires a non-empty file buffer");
  }

  await ensureFolder(args.siteId, args.driveId, folderPath);
  const uploaded = await graphUploadAuto({
    siteId: args.siteId,
    driveId: args.driveId,
    path: folderPath,
    fileName,
    buffer,
  });

  const webUrl = toText(uploaded.webUrl);
  if (!webUrl) {
    throw new Error("SharePoint upload succeeded but response is missing webUrl");
  }
  return webUrl;
}
