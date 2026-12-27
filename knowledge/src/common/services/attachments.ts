export interface IAttachment {
  name: string;
  contentType: string;
  size: number;
  /** Base64 file content. */
  content: string;
}

/** Microsoft Graph rejects sendMail requests over 4 MB, and base64 makes files a third bigger. */
export const MAX_TOTAL_BYTES: number = 3000000;

const SHRINK_ABOVE_BYTES: number = 700000;
const MAX_IMAGE_SIDE: number = 1600;

export function totalSize(attachments: { size: number }[]): number {
  return attachments.reduce((sum, a) => sum + a.size, 0);
}

export function formatSize(bytes: number): string {
  return bytes < 1000000 ? `${Math.max(1, Math.round(bytes / 1000))} KB` : `${(bytes / 1000000).toFixed(1)} MB`;
}

/** Scales a photo down so that phone pictures fit in an email. Returns undefined if the browser can't. */
async function shrinkImage(file: File): Promise<Blob | undefined> {
  try {
    const bitmap: ImageBitmap = await createImageBitmap(file);
    const scale: number = Math.min(1, MAX_IMAGE_SIDE / Math.max(bitmap.width, bitmap.height));
    const canvas: HTMLCanvasElement = document.createElement('canvas');
    canvas.width = Math.round(bitmap.width * scale);
    canvas.height = Math.round(bitmap.height * scale);
    const drawing: CanvasRenderingContext2D | null = canvas.getContext('2d');
    if (!drawing) {
      return undefined;
    }
    drawing.fillStyle = '#ffffff';
    drawing.fillRect(0, 0, canvas.width, canvas.height);
    drawing.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    bitmap.close();
    const blob: Blob | undefined = await new Promise(resolve =>
      canvas.toBlob(result => resolve(result || undefined), 'image/jpeg', 0.85));
    return blob && blob.size < file.size ? blob : undefined;
  } catch {
    return undefined;
  }
}

function toBase64(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader: FileReader = new FileReader();
    reader.onload = () => resolve((reader.result as string).split(',')[1] || '');
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

export async function readAttachment(file: File): Promise<IAttachment> {
  const shrunk: Blob | undefined =
    /^image\/(jpeg|png|webp)$/.test(file.type) && file.size > SHRINK_ABOVE_BYTES ? await shrinkImage(file) : undefined;
  const blob: Blob = shrunk || file;
  if (blob.size > MAX_TOTAL_BYTES) {
    throw new Error('Too large');
  }
  return {
    name: shrunk ? `${file.name.replace(/\.[^.]+$/, '')}.jpg` : file.name,
    contentType: blob.type || 'application/octet-stream',
    size: blob.size,
    content: await toBase64(blob)
  };
}
