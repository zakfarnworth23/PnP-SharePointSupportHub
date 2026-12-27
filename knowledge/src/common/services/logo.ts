export interface IEmailLogo {
  /** A PNG, as base64. */
  content: string;
  /** The size to show it at. */
  width: number;
  height: number;
}

const HEIGHT: number = 40;
const MAX_WIDTH: number = 280;

/**
 * The logo, ready to go inside an email. Outlook can't open pictures that are stored in SharePoint, and doesn't show SVG or
 * WebP, so it is drawn again as a PNG at twice the size it is shown at.
 */
export async function loadLogo(url: string): Promise<IEmailLogo | undefined> {
  if (!url) {
    return undefined;
  }
  try {
    const response: Response = await fetch(url, { credentials: 'same-origin' });
    if (!response.ok) {
      return undefined;
    }
    const address: string = URL.createObjectURL(await response.blob());
    try {
      const image: HTMLImageElement = new Image();
      await new Promise<void>((resolve, reject) => {
        image.onload = () => resolve();
        image.onerror = () => reject(new Error('The logo is not a picture.'));
        image.src = address;
      });
      // An SVG might not say what size it is.
      const ratio: number = image.naturalWidth && image.naturalHeight ? image.naturalWidth / image.naturalHeight : 4;
      const width: number = Math.min(MAX_WIDTH, Math.round(HEIGHT * ratio));
      const height: number = Math.round(width / ratio);
      const canvas: HTMLCanvasElement = document.createElement('canvas');
      canvas.width = width * 2;
      canvas.height = height * 2;
      canvas.getContext('2d')!.drawImage(image, 0, 0, canvas.width, canvas.height);
      return { content: canvas.toDataURL('image/png').split(',')[1], width, height };
    } finally {
      URL.revokeObjectURL(address);
    }
  } catch {
    // The email shows the organisation's name instead.
    return undefined;
  }
}
