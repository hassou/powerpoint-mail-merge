export interface InlineImage {
  contentId: string;
  contentType: string;
  contentBytes: string;
}

const EMBEDDED_IMAGE =
  /(\ssrc\s*=\s*)(["'])data:(image\/(?:png|jpe?g|gif));base64,([A-Za-z0-9+/=\s]+)\2/gi;

/**
 * Separates embedded pictures from a message, because many mail programs do not show pictures
 * embedded as data: addresses. The message refers to each picture by its content ID instead.
 */
export function extractInlineImages(html: string): { html: string; images: InlineImage[] } {
  const images: InlineImage[] = [];
  const result = html.replace(
    EMBEDDED_IMAGE,
    (_match, start: string, _quote: string, contentType: string, data: string) => {
      const contentBytes = data.replace(/\s/g, "");
      let image = images.find((known) => known.contentBytes === contentBytes);
      if (!image) {
        image = { contentId: `image${images.length + 1}@mailmerge`, contentType, contentBytes };
        images.push(image);
      }
      return `${start}"cid:${image.contentId}"`;
    }
  );
  return { html: result, images };
}
