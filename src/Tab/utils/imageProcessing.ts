import {
  MAX_COVER_HEIGHT,
  MAX_COVER_IMAGE_BYTES,
  MAX_COVER_WIDTH,
  MIN_QUALITY,
  OUTPUT_MIME,
  QUALITY_STEPS,
} from "./imageConstants";

const ALLOWED_COVER_TYPES = new Set(["image/png", "image/jpeg", "image/jpg", "image/webp"]);

export type CompressedCoverImage = {
  blob: Blob;
  dataUrl: string;
  mimeType: string;
  byteLength: number;
  width: number;
  height: number;
};

type LoadedImage =
  | { kind: "bitmap"; source: ImageBitmap; width: number; height: number }
  | { kind: "element"; source: HTMLImageElement; width: number; height: number; objectUrl: string };

function isAllowedCoverType(type: string): boolean {
  return ALLOWED_COVER_TYPES.has((type || "").toLowerCase());
}

function fitWithinBounds(
  width: number,
  height: number
): { width: number; height: number } {
  if (!width || !height) {
    return { width: MAX_COVER_WIDTH, height: MAX_COVER_HEIGHT };
  }

  const widthScale = MAX_COVER_WIDTH / width;
  const heightScale = MAX_COVER_HEIGHT / height;
  const scale = Math.min(1, widthScale, heightScale);

  return {
    width: Math.max(1, Math.round(width * scale)),
    height: Math.max(1, Math.round(height * scale)),
  };
}

function canvasToBlob(
  canvas: HTMLCanvasElement,
  type: string,
  quality: number
): Promise<Blob | null> {
  return new Promise((resolve) => {
    canvas.toBlob((blob) => resolve(blob), type, quality);
  });
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Could not read image."));
    reader.onload = () => resolve(typeof reader.result === "string" ? reader.result : "");
    reader.readAsDataURL(blob);
  });
}

async function loadViaImageBitmap(file: File): Promise<LoadedImage | null> {
  if (typeof createImageBitmap !== "function") return null;
  const bitmap = await createImageBitmap(file);
  return {
    kind: "bitmap",
    source: bitmap,
    width: bitmap.width,
    height: bitmap.height,
  };
}

async function loadViaImageElement(file: File): Promise<LoadedImage> {
  const objectUrl = URL.createObjectURL(file);

  try {
    const image = await new Promise<HTMLImageElement>((resolve, reject) => {
      const candidate = new Image();
      candidate.onerror = () => reject(new Error("Could not read image."));
      candidate.onload = () => resolve(candidate);
      candidate.src = objectUrl;
    });

    return {
      kind: "element",
      source: image,
      width: image.naturalWidth || image.width,
      height: image.naturalHeight || image.height,
      objectUrl,
    };
  } catch (error) {
    URL.revokeObjectURL(objectUrl);
    throw error;
  }
}

async function loadImage(file: File): Promise<LoadedImage> {
  const bitmap = await loadViaImageBitmap(file);
  if (bitmap) return bitmap;
  return loadViaImageElement(file);
}

function cleanupLoadedImage(image: LoadedImage) {
  if (image.kind === "bitmap") {
    image.source.close();
    return;
  }
  URL.revokeObjectURL(image.objectUrl);
}

function getQualities(): number[] {
  const unique = Array.from(new Set(QUALITY_STEPS.filter((value) => value >= MIN_QUALITY)));
  if (!unique.includes(MIN_QUALITY)) {
    unique.push(MIN_QUALITY);
  }
  return unique.sort((a, b) => b - a);
}

export async function compressCoverImage(file: File): Promise<CompressedCoverImage> {
  if (!isAllowedCoverType(file.type || "")) {
    throw new Error("Please choose a PNG, JPG, or WEBP image.");
  }

  const loaded = await loadImage(file);
  const { width, height } = fitWithinBounds(loaded.width, loaded.height);
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;

  const context = canvas.getContext("2d");
  if (!context) {
    cleanupLoadedImage(loaded);
    throw new Error("Could not load image preview.");
  }

  try {
    context.clearRect(0, 0, width, height);
    context.drawImage(loaded.source, 0, 0, width, height);

    let fallbackBlob: Blob | null = null;

    for (const quality of getQualities()) {
      const blob = await canvasToBlob(canvas, OUTPUT_MIME, quality);
      if (!blob) continue;
      fallbackBlob = blob;
      if (blob.size <= MAX_COVER_IMAGE_BYTES) {
        const dataUrl = await blobToDataUrl(blob);
        return {
          blob,
          dataUrl,
          mimeType: OUTPUT_MIME,
          byteLength: blob.size,
          width,
          height,
        };
      }
    }

    if (!fallbackBlob) {
      throw new Error("Could not load image preview.");
    }

    throw new Error("Cover image could not be compressed under 1.5MB. Please choose a different image.");
  } finally {
    cleanupLoadedImage(loaded);
  }
}

