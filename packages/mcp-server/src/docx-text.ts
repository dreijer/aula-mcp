import { crc32 } from 'node:zlib';
import { SaxesParser, type SaxesTagNS } from 'saxes';
import { type Entry, fromBufferPromise, type ZipFile } from 'yauzl';

export const DOCX_MAX_BYTES = 10 * 1024 * 1024;
const MAX_ENTRIES = 512;
const MAX_EXPANDED_BYTES = 64 * 1024 * 1024;
const MAX_METADATA_BYTES = 256 * 1024;
const MAX_DOCUMENT_BYTES = 16 * 1024 * 1024;
const MAX_XML_DEPTH = 128;
const MAX_TEXT = 100_000;
const CONTENT_TYPES = '[Content_Types].xml';
const ROOT_RELATIONSHIPS = '_rels/.rels';
const DOCUMENT = 'word/document.xml';
const PACKAGE_CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const OFFICE_DOCUMENT_REL_TYPES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
]);
const WORD_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
]);
const OMIT_WORD_ELEMENTS = new Set(['altChunk', 'del', 'drawing', 'moveFrom', 'object', 'pict']);

class DocxLimitError extends Error {}

function xmlParser() {
  const xml = new SaxesParser({ xmlns: true });
  xml.on('doctype', () => {
    throw new Error('DOCX XML must not contain a DTD');
  });
  xml.on('xmldecl', ({ encoding }) => {
    if (encoding && !/^utf-8$/i.test(encoding)) throw new Error('Expected UTF-8 DOCX XML');
  });
  return xml;
}

async function readXml(
  zip: ZipFile,
  entry: Entry,
  maxBytes: number,
  xml: ReturnType<typeof xmlParser>,
) {
  if (entry.uncompressedSize > maxBytes) throw new DocxLimitError();
  const decoder = new TextDecoder('utf-8', { fatal: true });
  const stream = await zip.openReadStreamPromise(entry);
  let bytes = 0;
  let checksum = 0;
  for await (const chunk of stream as AsyncIterable<Buffer>) {
    bytes += chunk.byteLength;
    if (bytes > maxBytes) throw new DocxLimitError();
    checksum = crc32(chunk, checksum);
    xml.write(decoder.decode(chunk, { stream: true }));
  }
  if (checksum !== entry.crc32) throw new Error('Invalid DOCX ZIP checksum');
  xml.write(decoder.decode()).close();
}

async function verifyPackage(zip: ZipFile, types: Entry, relationships: Entry) {
  const contentTypes = xmlParser();
  let depth = 0;
  let mainTypes = 0;
  contentTypes.on('opentag', (tag) => {
    if (++depth === 1 && (tag.uri !== PACKAGE_CONTENT_TYPES_NS || tag.local !== 'Types')) {
      throw new Error('Invalid DOCX content types');
    }
    if (depth > 2) throw new Error('Invalid DOCX content types');
    if (
      depth === 2 &&
      tag.uri === PACKAGE_CONTENT_TYPES_NS &&
      tag.local === 'Override' &&
      tag.attributes.PartName?.value === `/${DOCUMENT}`
    ) {
      if (tag.attributes.ContentType?.value !== MAIN_CONTENT_TYPE) {
        throw new Error('Not a macro-free Word document');
      }
      mainTypes++;
    }
  });
  contentTypes.on('closetag', () => depth--);
  await readXml(zip, types, MAX_METADATA_BYTES, contentTypes);
  if (mainTypes !== 1) throw new Error('Missing or ambiguous Word document content type');

  const rootRelationships = xmlParser();
  let mainRelationships = 0;
  rootRelationships.on('opentag', (tag) => {
    if (++depth === 1 && (tag.uri !== PACKAGE_REL_NS || tag.local !== 'Relationships')) {
      throw new Error('Invalid DOCX package relationships');
    }
    if (depth > 2) throw new Error('Invalid DOCX package relationships');
    if (
      depth === 2 &&
      tag.uri === PACKAGE_REL_NS &&
      tag.local === 'Relationship' &&
      OFFICE_DOCUMENT_REL_TYPES.has(tag.attributes.Type?.value ?? '')
    ) {
      const target = tag.attributes.Target?.value;
      const mode = tag.attributes.TargetMode?.value;
      if ((target !== DOCUMENT && target !== `/${DOCUMENT}`) || (mode && mode !== 'Internal')) {
        throw new Error('Unsupported Word document part');
      }
      mainRelationships++;
    }
  });
  rootRelationships.on('closetag', () => depth--);
  await readXml(zip, relationships, MAX_METADATA_BYTES, rootRelationships);
  if (mainRelationships !== 1) throw new Error('Missing or ambiguous Word document relationship');
}

async function readDocument(zip: ZipFile, document: Entry) {
  const xml = xmlParser();
  const stack: SaxesTagNS[] = [];
  let wordNs = '';
  let bodySeen = false;
  let inBody = false;
  let skipDepth = 0;
  let text = '';
  let truncated = false;

  function append(value: string) {
    const remaining = MAX_TEXT - text.length;
    if (value.length > remaining) truncated = true;
    if (remaining > 0) text += value.slice(0, remaining);
  }

  xml.on('opentag', (tag) => {
    const parent = stack.at(-1);
    stack.push(tag);
    if (stack.length > MAX_XML_DEPTH) throw new DocxLimitError();
    if (stack.length === 1) {
      if (tag.local !== 'document' || !WORD_NAMESPACES.has(tag.uri)) {
        throw new Error('Invalid Word document root');
      }
      wordNs = tag.uri;
    }
    if (stack.length === 2 && tag.uri === wordNs && tag.local === 'body') {
      if (bodySeen) throw new Error('Duplicate Word document body');
      bodySeen = inBody = true;
    }
    if (!inBody || skipDepth) return;
    if (tag.uri !== wordNs || OMIT_WORD_ELEMENTS.has(tag.local)) {
      skipDepth = stack.length;
      return;
    }
    if (parent?.uri === wordNs && parent.local === 'r') {
      if (tag.local === 'tab') append('\t');
      if (tag.local === 'br' || tag.local === 'cr') append('\n');
    }
  });

  function onText(value: string) {
    const tag = stack.at(-1);
    const parent = stack.at(-2);
    if (
      inBody &&
      !skipDepth &&
      tag?.uri === wordNs &&
      tag.local === 't' &&
      parent?.uri === wordNs &&
      parent.local === 'r'
    ) {
      append(value);
    }
  }
  xml.on('text', onText);
  xml.on('cdata', onText);
  xml.on('closetag', (tag) => {
    if (inBody && !skipDepth && tag.uri === wordNs && tag.local === 'p') append('\n');
    if (stack.length === skipDepth) skipDepth = 0;
    if (stack.length === 2) inBody = false;
    stack.pop();
  });

  await readXml(zip, document, MAX_DOCUMENT_BYTES, xml);
  if (!bodySeen) throw new Error('Missing Word document body');
  return { ok: true, text: text.trim(), truncated } as const;
}

export async function extractDocxText(data: Buffer) {
  try {
    const zip = await fromBufferPromise(data, {
      autoClose: false,
      lazyEntries: true,
      validateEntrySizes: true,
      strictFileNames: true,
    });
    try {
      if (zip.entryCount > MAX_ENTRIES) throw new DocxLimitError();
      const parts = new Map<string, Entry>();
      let expanded = 0;
      for await (const entry of zip.eachEntry()) {
        expanded += entry.uncompressedSize;
        if (expanded > MAX_EXPANDED_BYTES) throw new DocxLimitError();
        const name = entry.fileName.toLowerCase();
        if (parts.has(name) || entry.isEncrypted() || name === 'word/vbaproject.bin') {
          throw new Error('Unsupported or ambiguous DOCX package');
        }
        parts.set(name, entry);
      }
      // Never open attachment parts, styles, macros or arbitrary relationship targets.
      const types = parts.get(CONTENT_TYPES.toLowerCase());
      const relationships = parts.get(ROOT_RELATIONSHIPS);
      const document = parts.get(DOCUMENT);
      if (
        types?.fileName !== CONTENT_TYPES ||
        relationships?.fileName !== ROOT_RELATIONSHIPS ||
        document?.fileName !== DOCUMENT
      ) {
        throw new Error('Missing DOCX package parts');
      }
      await verifyPackage(zip, types, relationships);
      return await readDocument(zip, document);
    } finally {
      zip.close();
    }
  } catch (error) {
    return {
      ok: false,
      error: error instanceof DocxLimitError ? 'docx_resource_limit' : 'invalid_docx',
    } as const;
  }
}
