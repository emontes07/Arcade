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

async function ensureFolder(siteId: string, driveId: string, folderPath: string): Promise<void> {
  const segments = cleanPathSegments(folderPath);
  if (segments.length === 0) return;

  let currentPath = "";
  for (const segment of segments) {
    const nextPath = currentPath ? `${currentPath}/${segment}` : segment;
    const encodedNextPath = encodePathSegments(nextPath);

    try {
      await graphFetch(`/sites/${siteId}/drives/${driveId}/root:/${encodedNextPath}?$select=id,name`);
      currentPath = nextPath;
      continue;
    } catch (error) {
      if (!isNotFound(error)) throw error;
    }

    const encodedCurrentPath = encodePathSegments(currentPath);
    const createPath = encodedCurrentPath
      ? `/sites/${siteId}/drives/${driveId}/root:/${encodedCurrentPath}:/children`
      : `/sites/${siteId}/drives/${driveId}/root/children`;

    await graphFetch(createPath, {
      method: "POST",
      body: JSON.stringify({
        name: segment,
        folder: {},
        "@microsoft.graph.conflictBehavior": "replace",
      }),
    });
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
