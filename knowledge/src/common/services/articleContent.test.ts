/** @jest-environment jsdom */
import { cleanHtml, readContent } from './articleContent';

const SITE: string = 'https://contoso.sharepoint.com/sites/KnowledgeBase-it-help';
const text = (innerHTML: string, zoneIndex: number): unknown => ({ controlType: 4, innerHTML, position: { zoneIndex, sectionIndex: 1, controlIndex: 1 } });
const part = (webPartId: string, zoneIndex: number, webPartData: unknown = {}): unknown => ({ controlType: 3, webPartId, webPartData, position: { zoneIndex, sectionIndex: 1, controlIndex: 1 } });

it('never lets an article run anything', () => {
  const nasty: string = [
    '<p onclick="alert(1)" style="position:fixed">Hi<script>alert(1)</script></p>', '<img src="x" onerror="alert(1)">', '<a href="javascript:alert(1)">a</a>', '<a href="&#106;avascript:alert(1)">b</a>',
    '<iframe src="https://evil.example"></iframe>', '<svg><script>alert(1)</script></svg>', '<form action="https://evil.example"><input name="p"></form>', '<math><mtext></form><form><mglyph><style></math><img src onerror=alert(1)>',
    '<div data-imageurl="javascript:alert(1)"></div>', '<div data-imageurl=\'x" onerror="alert(1)\'></div>', '<img src="data:image/svg+xml,<svg onload=alert(1)>">', '<object data="x"></object>', '<base href="https://evil.example">',
    '<div data-imageurl="/a.png" data-linkurl="javascript:alert(1)" data-captiontext="<img src=x onerror=alert(1)>" data-alignment="x" data-widthpercentage="5;x"></div>', '<p align="x" width="9">a</p>'
  ].join('');
  const clean: string = cleanHtml(nasty, SITE);
  const holder: HTMLDivElement = document.createElement('div');
  holder.innerHTML = clean;
  Array.from(holder.querySelectorAll('*')).forEach(element => {
    expect(['P', 'IMG', 'A', 'DIV', 'FIGURE', 'FIGCAPTION']).toContain(element.tagName);
    Array.from(element.attributes).forEach(({ name, value }) => {
      expect(['href', 'src', 'alt', 'target', 'rel', 'loading']).toContain(name);
      expect(value).not.toMatch(/^\s*(javascript|data):/i);
    });
  });
});

it('keeps formatting, links and pictures', () => {
  const clean: string = cleanHtml('<h2 class="x">A</h2><ol start="3"><li><strong>Do</strong> this</li></ol><table><tbody><tr><td>1</td></tr></tbody></table><a href="/sites/x">Link</a>'
    + '<div class="imagePlugin" data-imageurl="/sites/a/pic.png" data-alttext="A menu"></div>', SITE);
  expect(clean).toBe('<h2>A</h2><ol start="3"><li><strong>Do</strong> this</li></ol><table><tbody><tr><td>1</td></tr></tbody></table><a href="/sites/x" target="_blank" rel="noopener noreferrer">Link</a>'
    + '<figure><img src="https://contoso.sharepoint.com/sites/a/pic.png" alt="A menu" loading="lazy"></figure>');
});

it('keeps the size and position a picture was given in the editor', () => {
  const picture = (more: string): string => cleanHtml(`<div class="imagePlugin" data-imageurl="/a.png" data-imagenaturalwidth="600" ${more}></div>`, SITE);
  const source: string = 'src="https://contoso.sharepoint.com/a.png" alt=""';
  expect(picture('data-width="155" data-widthpercentage="13" data-alignment="Center" data-captiontext="Swipe &lt;here&gt;"'))
    .toBe(`<figure style="text-align: center;"><img ${source} width="155" loading="lazy"><figcaption>Swipe &lt;here&gt;</figcaption></figure>`);
  expect(picture('data-width="600" data-widthpercentage="25.4"')).toBe(`<figure><img ${source} width="25%" loading="lazy"></figure>`);
  expect(picture('data-width="600" data-widthpercentage="100"')).toBe(`<figure><img ${source} loading="lazy"></figure>`);
  expect(picture('data-linkurl="https://example.com/"')).toContain('<a href="https://example.com/" target="_blank" rel="noopener noreferrer"><img');
  const webPart = (properties: unknown): unknown => readContent(JSON.stringify([part('d1d91016-032f-456d-98a4-721247c305e8', 1, { properties, serverProcessedContent: { imageSources: { imageSource: '/a.png' } } })]), SITE).blocks[0];
  expect(webPart({ alignment: 'Right', resizeCoefficient: 0.4, resizeDesiredWidth: 372 })).toMatchObject({ width: '372', align: 'right' });
  expect(webPart({ alignment: 'Center', resizeCoefficient: 1, resizeDesiredWidth: 930 })).toMatchObject({ width: undefined, align: 'center' });
});

it('puts text beside a picture where the editor does', () => {
  const beside = (attributes: string, after: string): string | null | undefined => {
    const holder: HTMLDivElement = document.createElement('div');
    holder.innerHTML = cleanHtml(`<div data-imageurl="/a.png" data-imagenaturalwidth="600" ${attributes}></div>${after}`, SITE);
    expect(holder.innerHTML).not.toContain('beside-');
    return holder.querySelector('figure')?.getAttribute('data-beside');
  };
  const small: string = 'data-width="155" data-height="155"';
  expect(beside(`data-alignment="Left" ${small}`, '<h2>Next</h2>')).toBe('left');
  expect(beside(`data-alignment="Right" ${small}`, '<p>&nbsp;</p><h2>Next</h2>')).toBe('right');
  // Blank lines were used to push the text underneath.
  expect(beside(`data-alignment="Left" ${small}`, `${'<p>&nbsp;</p>'.repeat(5)}<h2>Next</h2>`)).toBeNull();
  expect(beside(`data-alignment="Center" ${small}`, '<h2>Next</h2>')).toBeNull();
  expect(beside('data-alignment="Left" data-width="600"', '<h2>Next</h2>')).toBeNull();
  expect(beside(`data-alignment="Left" ${small}`, '')).toBeNull();
});

it('leaves out blank lines, but nothing with something in it', () => {
  const clean: string = cleanHtml('<p>One</p><p>&nbsp;</p><div data-imageurl="/a.png"></div><p><br></p><p><span>\u200b </span></p><h2> </h2><h2>Next</h2><p><img src="/b.png"></p><p>0</p>', SITE);
  const holder: HTMLDivElement = document.createElement('div');
  holder.innerHTML = clean;
  expect(Array.from(holder.children).map(e => e.tagName + (e.textContent || ''))).toEqual(['POne', 'FIGURE', 'H2Next', 'P', 'P0']);
});

it('leaves out SharePoint’s own title, except for its picture', () => {
  // As SharePoint keeps it.
  const title = (imageSources: Record<string, string>): string => JSON.stringify([part('cbe7b0a9-3504-44dd-a3a3-0e5cacd07788', 1, {
    title: 'Banner', properties: { title: 'Test Article', imageSourceType: 4, layoutType: 'FullWidthImage' }, serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources, links: {} }
  }), text('<p>One</p>', 2)]);
  expect(readContent(title({}), SITE).blocks).toEqual([{ kind: 'text', html: '<p>One</p>' }]);
  expect(readContent(title({ imageSource: '/sites/a/top.jpg' }), SITE).blocks[0]).toEqual({ kind: 'picture', url: 'https://contoso.sharepoint.com/sites/a/top.jpg', alt: '', caption: '' });
});

it('reads a page in order, without the footer, and lists its headings', () => {
  const { blocks, headings } = readContent(JSON.stringify([
    part('3f8a06d4-6c92-4e17-a5b8-d07e419c2b63', 9), text('<h2>What to do</h2><p>Two</p><h2> </h2>', 2), text('<p>One</p>', 1), text('<p>&nbsp;</p>', 3),
    part('D1D91016-032f-456d-98a4-721247c305e8', 4, { properties: { altText: 'Alt' }, serverProcessedContent: { imageSources: { imageSource: '/sites/a/b.png' }, searchablePlainTexts: { captionText: 'Cap' } } }),
    part('2161a1c6-db61-4731-b97c-3cdb303f7cbb', 5), part('275c0095-a77e-4f6d-a2a0-6a7626911518', 6, { title: 'Stream' }), { controlType: 0 }, { pageSettingsSlice: {} }
  ]), SITE);
  expect(blocks.map(b => b.kind)).toEqual(['text', 'text', 'picture', 'line', 'other']);
  expect(blocks[0]).toEqual({ kind: 'text', html: '<p>One</p>' });
  expect(blocks[2]).toEqual({ kind: 'picture', url: 'https://contoso.sharepoint.com/sites/a/b.png', alt: 'Alt', caption: 'Cap', width: undefined, align: undefined });
  expect(headings).toEqual([{ id: 'article-part-1', text: 'What to do' }]);
  expect(readContent(undefined, SITE)).toEqual({ blocks: [], headings: [] });
});
