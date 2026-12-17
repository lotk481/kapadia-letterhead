import { crc32, deflateRawSync, inflateRawSync } from "node:zlib";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT = "http://schemas.openxmlformats.org/package/2006/content-types";

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W}">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="character" w:styleId="Hyperlink">
    <w:name w:val="Hyperlink"/>
    <w:rPr>
      <w:color w:val="404040"/>
      <w:u w:val="none"/>
    </w:rPr>
  </w:style>
</w:styles>
`;

const FONT_TABLE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="${W}">
  <w:font w:name="Calibri"><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>
  <w:font w:name="Times New Roman"><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>
  <w:font w:name="Wingdings"><w:charset w:val="02"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font>
</w:fonts>
`;

const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${W}">
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>
`;

function u32(n) {
  return n >>> 0;
}

function zipFiles(files) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const file of files) {
    const name = Buffer.from(file.name, "utf8");
    const data = Buffer.isBuffer(file.data) ? file.data : Buffer.from(file.data);
    const compressed = deflateRawSync(data);
    const useDeflate = compressed.length < data.length;
    const method = useDeflate ? 8 : 0;
    const payload = useDeflate ? compressed : data;
    const crc = u32(crc32(data));
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0x5d8f, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(payload.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    const localRecord = Buffer.concat([local, name, payload]);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x5d8f, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(payload.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    locals.push(localRecord);
    centrals.push(Buffer.concat([central, name]));
    offset += localRecord.length;
  }
  const centralDir = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(centralDir.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);
  return Buffer.concat([...locals, centralDir, eocd]);
}

export function unzipSync(buffer) {
  const data = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer);
  let eocd = -1;
  const min = Math.max(0, data.length - 22 - 65535);
  for (let i = data.length - 22; i >= min; i--) {
    if (data.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("ZIP end of directory not found.");
  const count = data.readUInt16LE(eocd + 10);
  let p = data.readUInt32LE(eocd + 16);
  const out = new Map();
  for (let n = 0; n < count; n++) {
    if (data.readUInt32LE(p) !== 0x02014b50) throw new Error("Bad ZIP central directory.");
    const method = data.readUInt16LE(p + 10);
    const compSize = data.readUInt32LE(p + 20);
    const nameLen = data.readUInt16LE(p + 28);
    const extraLen = data.readUInt16LE(p + 30);
    const commentLen = data.readUInt16LE(p + 32);
    const localOff = data.readUInt32LE(p + 42);
    const name = data.subarray(p + 46, p + 46 + nameLen).toString("utf8");
    const localNameLen = data.readUInt16LE(localOff + 26);
    const localExtraLen = data.readUInt16LE(localOff + 28);
    const start = localOff + 30 + localNameLen + localExtraLen;
    const comp = data.subarray(start, start + compSize);
    let bytes;
    if (method === 0) bytes = Buffer.from(comp);
    else if (method === 8) bytes = inflateRawSync(comp);
    else throw new Error("Unsupported ZIP method " + method);
    out.set(name, bytes);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

export function extractHeaderInner(headerXml) {
  const text = String(headerXml).replace(/^\uFEFF/, "").replace(/<\?xml[^?]*\?>/, "");
  const open = text.indexOf("<w:hdr");
  const openEnd = text.indexOf(">", open);
  const close = text.lastIndexOf("</w:hdr>");
  if (open < 0 || openEnd < 0 || close < 0 || close < openEnd) {
    throw new Error("Letterhead header root was not found.");
  }
  return text.slice(openEnd + 1, close);
}

function contentTypes(overrides) {
  const lines = overrides
    .map(([name, type]) => `  <Override PartName="${name}" ContentType="${type}"/>`)
    .join("\n");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${CT}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="xml" ContentType="application/xml"/>
${lines}
</Types>
`;
}

function packageRels() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
`;
}

function payloadDocumentXml(inner) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}">
  <w:body>
${inner}
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>
      <w:pgMar w:top="1094" w:right="1267" w:bottom="1008" w:left="1267" w:header="518" w:footer="490" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
`;
}

function payloadRels() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/kapadia_lh_logo1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:tejas@kapadialaw.com" TargetMode="External"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:michelle@kapadialaw.com" TargetMode="External"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>
`;
}

function escapeXml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function paragraphXml(text) {
  return `<w:p><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function wrapBase64(buf) {
  const raw = buf.toString("base64");
  const lines = [];
  for (let i = 0; i < raw.length; i += 76) lines.push(raw.slice(i, i + 76));
  return lines.join("\n");
}

function xmlPart(name, contentType, xml, padding) {
  const pad = padding ? ` pkg:padding="${padding}"` : "";
  return `<pkg:part pkg:name="${name}" pkg:contentType="${contentType}"${pad}><pkg:xmlData>${xml.replace(/<\?xml[^?]*\?>/, "")}</pkg:xmlData></pkg:part>`;
}

/**
 * Docx whose body is the letterhead, for header.insertFileFromBase64,
 * plus the same package as Flat OPC for header.insertOoxml.
 */
export function buildInsertPayload(source) {
  const inner = extractHeaderInner(source.headerXml);
  const documentXml = payloadDocumentXml(inner);
  const rels = payloadRels();
  const types = contentTypes([
    ["/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"],
    ["/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"],
    ["/word/fontTable.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"],
    ["/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"],
  ]);
  const docx = zipFiles([
    { name: "[Content_Types].xml", data: types },
    { name: "_rels/.rels", data: packageRels() },
    { name: "word/document.xml", data: documentXml },
    { name: "word/_rels/document.xml.rels", data: rels },
    { name: "word/styles.xml", data: STYLES },
    { name: "word/fontTable.xml", data: FONT_TABLE },
    { name: "word/settings.xml", data: SETTINGS },
    { name: "word/media/kapadia_lh_logo1.png", data: source.logo },
  ]);
  const ooxml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
${xmlPart("/_rels/.rels", "application/vnd.openxmlformats-package.relationships+xml", packageRels(), "512")}
${xmlPart("/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", rels, "256")}
${xmlPart("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", documentXml)}
${xmlPart("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", STYLES)}
${xmlPart("/word/fontTable.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml", FONT_TABLE)}
${xmlPart("/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml", SETTINGS)}
<pkg:part pkg:name="/word/media/kapadia_lh_logo1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>${wrapBase64(source.logo)}</pkg:binaryData></pkg:part>
${xmlPart("/[Content_Types].xml", "application/xml", types, "256")}
</pkg:package>
`;
  return {
    docx,
    ooxml,
    base64: docx.toString("base64"),
    inner,
  };
}

/**
 * Flat OPC and docx whose body is the continuation header, for the primary
 * header paste. No image and no relationships beyond styles.
 */
export function buildContinuationPayload(headerXml) {
  const inner = extractHeaderInner(headerXml);
  const documentXml = payloadDocumentXml(inner);
  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>
`;
  const types = contentTypes([
    ["/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"],
    ["/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"],
    ["/word/fontTable.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"],
    ["/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"],
  ]);
  const docx = zipFiles([
    { name: "[Content_Types].xml", data: types },
    { name: "_rels/.rels", data: packageRels() },
    { name: "word/document.xml", data: documentXml },
    { name: "word/_rels/document.xml.rels", data: rels },
    { name: "word/styles.xml", data: STYLES },
    { name: "word/fontTable.xml", data: FONT_TABLE },
    { name: "word/settings.xml", data: SETTINGS },
  ]);
  const ooxml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
${xmlPart("/_rels/.rels", "application/vnd.openxmlformats-package.relationships+xml", packageRels(), "512")}
${xmlPart("/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", rels, "256")}
${xmlPart("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", documentXml)}
${xmlPart("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", STYLES)}
${xmlPart("/word/fontTable.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml", FONT_TABLE)}
${xmlPart("/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml", SETTINGS)}
${xmlPart("/[Content_Types].xml", "application/xml", types, "256")}
</pkg:package>
`;
  return { xml: headerXml, ooxml, base64: docx.toString("base64"), docx };
}

/**
 * A real letter: the template header on page 1, the continuation header on
 * later pages, and the supplied body paragraphs left as the document text.
 */
export function buildSampleLetter(source, options = {}) {
  if (!source.continuationXml) throw new Error("Continuation header is missing.");
  const page1 = options.page1 || [
    "This line is the letter body. Insert Letterhead does not change it.",
  ];
  const page2 = options.page2 || [
    "This is page two. The letterhead should not appear here.",
  ];
  const body = [
    ...page1.map(paragraphXml),
    `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`,
    ...page2.map(paragraphXml),
  ].join("");
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:r="${R}">
  <w:body>${body}<w:sectPr>
    <w:headerReference w:type="default" r:id="rIdHeaderDefault"/>
    <w:headerReference w:type="first" r:id="rIdHeaderFirst"/>
    <w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>
    <w:pgMar w:top="1094" w:right="${options.right || 1267}" w:bottom="1008" w:left="${options.left || 1267}" w:header="518" w:footer="490" w:gutter="0"/>
    <w:titlePg/>
  </w:sectPr></w:body>
</w:document>
`;
  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL}">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rIdHeaderDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdHeaderFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
</Relationships>
`;
  const types = contentTypes([
    ["/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"],
    ["/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"],
    ["/word/fontTable.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"],
    ["/word/settings.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"],
    ["/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"],
    ["/word/header2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"],
  ]);
  return zipFiles([
    { name: "[Content_Types].xml", data: types },
    { name: "_rels/.rels", data: packageRels() },
    { name: "word/document.xml", data: documentXml },
    { name: "word/_rels/document.xml.rels", data: rels },
    { name: "word/styles.xml", data: STYLES },
    { name: "word/fontTable.xml", data: FONT_TABLE },
    { name: "word/settings.xml", data: SETTINGS },
    { name: "word/header1.xml", data: source.continuationXml },
    { name: "word/header2.xml", data: source.headerXml },
    { name: "word/_rels/header2.xml.rels", data: source.headerRels },
    { name: "word/media/kapadia_lh_logo1.png", data: source.logo },
  ]);
}

export function textNodes(xml) {
  const out = [];
  const re = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
  let match;
  while ((match = re.exec(xml))) {
    out.push(match[1].replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">"));
  }
  return out;
}
