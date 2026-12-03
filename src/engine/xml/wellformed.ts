import { SaxesParser } from 'saxes';

/** Returns null when the XML is well-formed, otherwise the parser's error message. */
export function wellFormedError(xml: string): string | null {
  const parser = new SaxesParser({ xmlns: false, position: true });
  let error: string | null = null;
  parser.on('error', (err) => {
    error ??= err.message;
  });
  try {
    parser.write(xml).close();
  } catch (err) {
    error ??= (err as Error).message;
  }
  return error;
}
