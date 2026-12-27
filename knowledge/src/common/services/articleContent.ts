import DOMPurify from 'dompurify';

/** Part of an article, in the order it's read. */
export type IArticleBlock =
  | { kind: 'text'; html: string }
  | { kind: 'picture'; url: string; alt: string; caption: string; width?: string; align?: Align }
  | { kind: 'line' }
  /** Something that only SharePoint's own page can show, such as a video. */
  | { kind: 'other'; name: string };

type Align = 'left' | 'center' | 'right';

export interface IHeading {
  id: string;
  text: string;
}

const PICTURE: string = 'd1d91016-032f-456d-98a4-721247c305e8';
const LINE: string = '2161a1c6-db61-4731-b97c-3cdb303f7cbb';
const SPACE: string = '8654b779-4886-46d4-8ffb-b5ed960ee986';
/** The title at the top of the page, which SharePoint calls Banner. The portal shows the title itself, so only a picture is wanted from it. */
const TITLE_AREA: string = 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788';
const FOOTER: string = '3f8a06d4-6c92-4e17-a5b8-d07e419c2b63';

interface IControl {
  controlType?: number;
  innerHTML?: string;
  webPartId?: string;
  position?: { zoneIndex?: number; sectionIndex?: number; controlIndex?: number };
  webPartData?: {
    title?: string;
    properties?: { altText?: string; imageSource?: string; captionText?: string; alignment?: string; resizeCoefficient?: number; resizeDesiredWidth?: number };
    serverProcessedContent?: { imageSources?: Record<string, string>; searchablePlainTexts?: Record<string, string> };
  };
}

const toAlign = (value: string | null | undefined): Align | undefined => // eslint-disable-line @rushstack/no-new-null
  (['left', 'center', 'right'] as Align[]).filter(align => align === (value || '').toLowerCase())[0];

/** The size someone dragged a picture to in SharePoint's editor, or empty if they left it alone. */
function chosenWidth(box: Element): string {
  const read = (name: string): number => Number(box.getAttribute(`data-${name}`)) || 0;
  const [width, natural, percentage] = [read('width'), read('imagenaturalwidth'), read('widthpercentage')];
  return width > 0 && natural > 0 && width < natural ? String(Math.round(width)) : percentage > 0 && percentage < 100 ? `${Math.max(1, Math.round(percentage))}%` : '';
}

const isBlank = (element: Element): boolean =>
  !(element.textContent || '').replace(/[\s\u00a0\u200b\ufeff]/g, '') && !element.querySelector('img, figure, table, hr, [data-imageurl]');

/** Wider than this, there isn't room for text beside a picture. */
const WIDEST_BESIDE: number = 420;
const BLANK_LINE: number = 36;

/**
 * In the editor, text goes beside a picture on the left or right. People who want it underneath press Enter until it gets there,
 * so enough blank lines after a picture to do that mean underneath.
 */
function isBeside(box: Element): boolean {
  const align: Align | undefined = toAlign(box.getAttribute('data-alignment'));
  const width: number = Number(box.getAttribute('data-width')) || 0;
  if ((align !== 'left' && align !== 'right') || !width || width > WIDEST_BESIDE) {
    return false;
  }
  let blanks: number = 0;
  let next: Element | null = box.nextElementSibling;
  while (next && isBlank(next)) {
    blanks++;
    next = next.nextElementSibling;
  }
  const height: number = Number(box.getAttribute('data-height')) || width;
  return !!next && blanks * BLANK_LINE < height * 0.6;
}

/** The address if it's safe to show a picture from, or empty. */
function pictureUrl(value: string | null | undefined, site: string): string { // eslint-disable-line @rushstack/no-new-null
  try {
    const url: URL = new URL(value || '', site);
    return value && url.protocol === 'https:' ? url.href : '';
  } catch {
    return '';
  }
}

/** Only formatting, links and pictures are kept. Anyone who can write an article can put anything in a page's text. */
export function cleanHtml(html: string, site: string): string {
  const body: HTMLElement = new DOMParser().parseFromString(html, 'text/html').body;
  // SharePoint keeps pictures inside text as empty boxes, and fills them in on its own page.
  Array.from(body.querySelectorAll('[data-imageurl]')).forEach(box => {
    const image: HTMLImageElement = document.createElement('img');
    image.setAttribute('src', box.getAttribute('data-imageurl') || '');
    image.setAttribute('alt', box.getAttribute('data-alttext') || box.getAttribute('data-alt') || '');
    image.setAttribute('width', chosenWidth(box));
    const figure: HTMLElement = document.createElement('figure');
    // Told apart from an ordinary position by the word before it, until it has been cleaned.
    figure.setAttribute('align', `${isBeside(box) ? 'beside-' : ''}${toAlign(box.getAttribute('data-alignment')) || ''}`);
    const address: string | null = box.getAttribute('data-linkurl');
    if (address) {
      const link: HTMLAnchorElement = document.createElement('a');
      link.setAttribute('href', address);
      link.appendChild(image);
      figure.appendChild(link);
    } else {
      figure.appendChild(image);
    }
    const caption: string = (box.getAttribute('data-captiontext') || '').trim();
    if (caption) {
      const text: HTMLElement = document.createElement('figcaption');
      text.textContent = caption;
      figure.appendChild(text);
    }
    box.replaceWith(figure);
  });
  const clean: DocumentFragment | null = DOMPurify.sanitize(body.innerHTML, {
    ALLOWED_TAGS: ['p', 'br', 'h2', 'h3', 'h4', 'h5', 'strong', 'b', 'em', 'i', 'u', 's', 'sub', 'sup', 'ul', 'ol', 'li', 'a', 'blockquote', 'pre', 'code',
      'table', 'thead', 'tbody', 'tr', 'th', 'td', 'figure', 'figcaption', 'img', 'span', 'div', 'hr'],
    ALLOWED_ATTR: ['href', 'src', 'alt', 'width', 'align', 'start', 'colspan', 'rowspan'],
    ALLOW_DATA_ATTR: false,
    ALLOW_ARIA_ATTR: false,
    RETURN_DOM_FRAGMENT: true
  });
  if (!clean) {
    return '';
  }
  Array.from(clean.querySelectorAll('img')).forEach(image => {
    const url: string = pictureUrl(image.getAttribute('src'), site);
    if (url) { image.setAttribute('src', url); image.setAttribute('loading', 'lazy'); } else { image.remove(); }
  });
  // The editor leaves blank lines, mostly around pictures. The design has its own spacing, so they only make big gaps.
  Array.from(clean.querySelectorAll('p, h2, h3, h4, h5')).forEach(element => {
    if (isBlank(element)) { element.remove(); }
  });
  Array.from(clean.querySelectorAll('[width]')).forEach(element => {
    if (element.tagName !== 'IMG' || !/^\d{1,4}%?$/.test(element.getAttribute('width') || '')) { element.removeAttribute('width'); }
  });
  Array.from(clean.querySelectorAll<HTMLElement>('[align]')).forEach(element => {
    const value: string = element.getAttribute('align') || '';
    const align: Align | undefined = toAlign(value.replace(/^beside-/, ''));
    element.removeAttribute('align');
    if (align && element.tagName === 'FIGURE' && /^beside-/.test(value)) {
      element.setAttribute('data-beside', align);
    } else if (align) { element.style.textAlign = align; }
  });
  Array.from(clean.querySelectorAll('a')).forEach(link => {
    link.setAttribute('target', '_blank');
    link.setAttribute('rel', 'noopener noreferrer');
  });
  const holder: HTMLDivElement = document.createElement('div');
  holder.appendChild(clean);
  return holder.innerHTML;
}

/** Reads what SharePoint keeps for a page. Columns are put one after another. */
export function readContent(canvas: string | undefined, site: string): { blocks: IArticleBlock[]; headings: IHeading[] } {
  const controls: IControl[] = JSON.parse(canvas || '[]');
  const at = ({ position = {} }: IControl): number[] => [position.zoneIndex || 0, position.sectionIndex || 0, position.controlIndex || 0];
  const headings: IHeading[] = [];
  const blocks: IArticleBlock[] = [];
  controls.slice().sort((a, b) => {
    const [x, y] = [at(a), at(b)];
    return x[0] - y[0] || x[1] - y[1] || x[2] - y[2];
  }).forEach(control => {
    if (control.controlType === 4) {
      const holder: HTMLDivElement = document.createElement('div');
      holder.innerHTML = cleanHtml(control.innerHTML || '', site);
      Array.from(holder.querySelectorAll('h2')).forEach(heading => {
        const text: string = (heading.textContent || '').trim();
        if (text) {
          heading.id = `article-part-${headings.length + 1}`;
          headings.push({ id: heading.id, text });
        }
      });
      if ((holder.textContent || '').trim() || holder.querySelector('img')) { blocks.push({ kind: 'text', html: holder.innerHTML }); }
    } else if (control.controlType === 3) {
      const id: string = (control.webPartId || '').toLowerCase();
      const data = control.webPartData || {};
      const content = data.serverProcessedContent || {};
      const url: string = id === PICTURE || id === TITLE_AREA ? pictureUrl(content.imageSources?.imageSource || data.properties?.imageSource, site) : '';
      if (url) {
        const { altText = '', captionText = '', alignment, resizeCoefficient = 1, resizeDesiredWidth = 0 } = data.properties || {};
        const resized: boolean = id === PICTURE && resizeCoefficient > 0 && resizeCoefficient < 1;
        blocks.push({
          kind: 'picture', url, alt: altText, caption: content.searchablePlainTexts?.captionText || captionText,
          width: resized ? resizeDesiredWidth > 0 ? String(Math.round(resizeDesiredWidth)) : `${Math.round(resizeCoefficient * 100)}%` : undefined,
          align: toAlign(alignment)
        });
      } else if (id === LINE) {
        blocks.push({ kind: 'line' });
      } else if ([FOOTER, SPACE, PICTURE, TITLE_AREA].indexOf(id) === -1) {
        blocks.push({ kind: 'other', name: data.title || 'Something else' });
      }
    }
  });
  return { blocks, headings };
}
