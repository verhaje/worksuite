import JSZip from 'jszip';
import type { ParsedSlide, AnyShape, ShapeBase, PictureShape, TextContent, TextRun, Background, DiagramShape, DiagramNode, LineShape, TableShape, TableCell, ChartShape } from '../types';

const EMU_PER_PT = 12700;

// ─── XML escaping ────────────────────────────────────────────────────────────

function esc(s: unknown): string {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function hexToOOXML(hex: string | null | undefined): string {
  return (hex ?? '#000000').replace('#', '').toUpperCase().slice(0, 6);
}

/**
 * Lightens a hex colour (without leading #) toward white by `steps` units of 20/255.
 * Used for diagram node colouring in PPTX output.
 */
function lightenHexForPptx(hex: string, steps: number): string {
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  const amt = steps / 255;
  const nr = Math.min(255, Math.round(r + (255 - r) * amt));
  const ng = Math.min(255, Math.round(g + (255 - g) * amt));
  const nb = Math.min(255, Math.round(b + (255 - b) * amt));
  return [nr, ng, nb].map(c => c.toString(16).padStart(2, '0')).join('');
}

// ─── Static OOXML templates ───────────────────────────────────────────────────

const CONTENT_TYPES = (slideCount: number, notesSlideIndices: number[] = []): string => {
  const slideOverrides = Array.from({ length: slideCount }, (_, i) =>
    `  <Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
  ).join('\n');
  const notesOverrides = notesSlideIndices.map(n =>
    `  <Override PartName="/ppt/notesSlides/notesSlide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`
  ).join('\n');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
${slideOverrides}${notesOverrides ? '\n' + notesOverrides : ''}
</Types>`;
};

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr lastClr="000000" val="windowText"/></a:dk1>
      <a:lt1><a:sysClr lastClr="FFFFFF" val="window"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A9D18E"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
        <a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
        <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>
        <a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:lumMod val="102000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="90000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;

const SLIDE_MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lstStyle/></p:titleStyle>
    <p:bodyStyle><a:lstStyle/></p:bodyStyle>
    <p:otherStyle><a:lstStyle/></p:otherStyle>
  </p:txStyles>
</p:sldMaster>`;

const SLIDE_MASTER_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

const SLIDE_LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

const SLIDE_LAYOUT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

export interface SerializeOptions {
  basePptx?: ArrayBuffer | null;
  unchangedSourceSlides?: Array<{ index: number; sourcePath: string; sourceRelsPath: string }>;
}

// ─── Main serializer ─────────────────────────────────────────────────────────

export class PPTXSerializer {
  /**
   * Serialize the slide array into a PPTX Blob.
   * Images whose src is a blob: URL will be embedded.
   */
  async serialize(slides: ParsedSlide[], options: SerializeOptions = {}): Promise<Blob> {
    const imageMap = new Map<string, { id: string; ext: string; data: Blob }>();
    const slideXMLs: Array<{ xml: string; rels: string }> = [];
    for (let i = 0; i < slides.length; i++) {
      const result = await this.buildSlideXML(slides[i], i, imageMap);
      slideXMLs.push(result);
    }

    if (options.basePptx) {
      return this.serializeFromBaseArchive(slides, slideXMLs, imageMap, options);
    }

    return this.serializeFromScratch(slides, slideXMLs, imageMap);
  }

  private async serializeFromScratch(
    slides: ParsedSlide[],
    slideXMLs: Array<{ xml: string; rels: string }>,
    imageMap: Map<string, { id: string; ext: string; data: Blob }>,
  ): Promise<Blob> {
    const zip = new JSZip();

    for (const [, imgInfo] of imageMap) {
      zip.file(`ppt/media/${imgInfo.id}.${imgInfo.ext}`, imgInfo.data);
    }

    zip.file('[Content_Types].xml', CONTENT_TYPES(
      slides.length,
      slides.map((s, i) => s.speakerNotes ? i + 1 : 0).filter(Boolean) as number[],
    ));
    zip.file('_rels/.rels', ROOT_RELS);
    zip.file('ppt/theme/theme1.xml', THEME);
    zip.file('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER);
    zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', SLIDE_MASTER_RELS);
    zip.file('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT);
    zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', SLIDE_LAYOUT_RELS);

    const firstSlide = slides[0];
    const cx = firstSlide?.slideSize?.cx ?? 9144000;
    const cy = firstSlide?.slideSize?.cy ?? 5143500;
    zip.file('ppt/presentation.xml', this.buildPresentationXML(slides.length, cx, cy));
    zip.file('ppt/_rels/presentation.xml.rels', this.buildPresentationRels(slides.length));

    for (let i = 0; i < slideXMLs.length; i++) {
      zip.file(`ppt/slides/slide${i + 1}.xml`, slideXMLs[i].xml);
      zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, slideXMLs[i].rels);
      if (slides[i].speakerNotes) {
        zip.file(`ppt/notesSlides/notesSlide${i + 1}.xml`, this.buildNotesSlideXML(slides[i].speakerNotes!, i + 1));
        zip.file(`ppt/notesSlides/_rels/notesSlide${i + 1}.xml.rels`, this.buildNotesSlideRels(i + 1));
      }
    }

    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  }

  private async serializeFromBaseArchive(
    slides: ParsedSlide[],
    slideXMLs: Array<{ xml: string; rels: string }>,
    imageMap: Map<string, { id: string; ext: string; data: Blob }>,
    options: SerializeOptions,
  ): Promise<Blob> {
    const baseBuffer = options.basePptx as ArrayBuffer;
    const zip = await JSZip.loadAsync(baseBuffer.slice(0));
    const unchangedByIndex = new Map<number, { sourcePath: string; sourceRelsPath: string }>();
    for (const item of options.unchangedSourceSlides ?? []) {
      unchangedByIndex.set(item.index, { sourcePath: item.sourcePath, sourceRelsPath: item.sourceRelsPath });
    }

    for (const [, imgInfo] of imageMap) {
      zip.file(`ppt/media/${imgInfo.id}.${imgInfo.ext}`, imgInfo.data);
    }

    const sourceSlideXmlByIndex = new Map<number, string>();
    const sourceSlideRelsByIndex = new Map<number, string>();

    for (let i = 0; i < slides.length; i++) {
      const source = unchangedByIndex.get(i);
      if (!source) continue;

      const sourceSlideEntry = zip.file(source.sourcePath);
      if (sourceSlideEntry) {
        sourceSlideXmlByIndex.set(i, await sourceSlideEntry.async('string'));
      }

      const sourceRelsEntry = zip.file(source.sourceRelsPath);
      if (sourceRelsEntry) {
        sourceSlideRelsByIndex.set(i, await sourceRelsEntry.async('string'));
      }
    }

    for (const filePath of Object.keys(zip.files)) {
      if (/^ppt\/slides\/slide\d+\.xml$/i.test(filePath) || /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(filePath)) {
        zip.remove(filePath);
      }
    }

    for (let i = 0; i < slides.length; i++) {
      const targetSlidePath = `ppt/slides/slide${i + 1}.xml`;
      const targetRelsPath = `ppt/slides/_rels/slide${i + 1}.xml.rels`;
      const preservedSlideXml = sourceSlideXmlByIndex.get(i);
      const preservedSlideRels = sourceSlideRelsByIndex.get(i);
      zip.file(targetSlidePath, preservedSlideXml ?? slideXMLs[i].xml);
      zip.file(targetRelsPath, preservedSlideRels ?? slideXMLs[i].rels);

      // For changed slides with speaker notes, write notes file + rels
      if (!preservedSlideXml && slides[i].speakerNotes) {
        zip.file(`ppt/notesSlides/notesSlide${i + 1}.xml`, this.buildNotesSlideXML(slides[i].speakerNotes!, i + 1));
        zip.file(`ppt/notesSlides/_rels/notesSlide${i + 1}.xml.rels`, this.buildNotesSlideRels(i + 1));
      }
    }

    const structureChanged = slides.some((slide, index) => {
      const expectedSlidePath = `ppt/slides/slide${index + 1}.xml`;
      const expectedRelsPath = `ppt/slides/_rels/slide${index + 1}.xml.rels`;
      return slide.sourceSlidePath !== expectedSlidePath || slide.sourceSlideRelsPath !== expectedRelsPath;
    });

    if (structureChanged) {
      const firstSlide = slides[0];
      const cx = firstSlide?.slideSize?.cx ?? 9144000;
      const cy = firstSlide?.slideSize?.cy ?? 5143500;
      const existingPresentationXml = await zip.file('ppt/presentation.xml')?.async('string');
      const existingPresentationRels = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string');
      const existingContentTypes = await zip.file('[Content_Types].xml')?.async('string');
      const notesSlideIndices = slides.map((s, i) => s.speakerNotes ? i + 1 : 0).filter(Boolean) as number[];

      zip.file('ppt/presentation.xml', this.patchPresentationXmlMinimal(existingPresentationXml ?? '', slides.length, cx, cy));
      zip.file('ppt/_rels/presentation.xml.rels', this.patchPresentationRelsMinimal(existingPresentationRels ?? '', slides.length));
      zip.file('[Content_Types].xml', this.patchContentTypesMinimal(existingContentTypes ?? '', slides.length, notesSlideIndices));
    }

    if (!zip.file('_rels/.rels')) zip.file('_rels/.rels', ROOT_RELS);
    if (!zip.file('ppt/theme/theme1.xml')) zip.file('ppt/theme/theme1.xml', THEME);
    if (!zip.file('ppt/slideMasters/slideMaster1.xml')) zip.file('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER);
    if (!zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels')) zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', SLIDE_MASTER_RELS);
    if (!zip.file('ppt/slideLayouts/slideLayout1.xml')) zip.file('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT);
    if (!zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels')) zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', SLIDE_LAYOUT_RELS);
    if (!zip.file('[Content_Types].xml')) zip.file('[Content_Types].xml', CONTENT_TYPES(slides.length,
      (slides.map((s, i) => s.speakerNotes ? i + 1 : 0).filter(Boolean) as number[])));

    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  }

  private patchPresentationXmlMinimal(existingXml: string, slideCount: number, cx: number, cy: number): string {
    const parser = new DOMParser();
    const doc = parser.parseFromString(existingXml, 'text/xml');
    const root = doc.documentElement;
    if (!root || root.tagName === 'parsererror') {
      return this.buildPresentationXML(slideCount, cx, cy);
    }

    const pNs = root.namespaceURI || 'http://schemas.openxmlformats.org/presentationml/2006/main';
    const rNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const prefix = root.prefix || 'p';

    let sldIdLst = doc.getElementsByTagName(`${prefix}:sldIdLst`)[0] as Element | undefined;
    if (!sldIdLst) {
      sldIdLst = doc.getElementsByTagName('p:sldIdLst')[0] as Element | undefined;
    }
    if (!sldIdLst) {
      sldIdLst = doc.createElementNS(pNs, `${prefix}:sldIdLst`);
      root.appendChild(sldIdLst);
    }

    const existingIds = Array.from(sldIdLst.children)
      .map((el) => Number.parseInt(el.getAttribute('id') ?? '', 10))
      .filter((n) => Number.isFinite(n));
    const maxExisting = existingIds.length ? Math.max(...existingIds) : 255;

    while (sldIdLst.firstChild) {
      sldIdLst.removeChild(sldIdLst.firstChild);
    }

    for (let i = 0; i < slideCount; i++) {
      const idValue = existingIds[i] ?? (maxExisting + (i - existingIds.length + 1));
      const sldId = doc.createElementNS(pNs, `${prefix}:sldId`);
      sldId.setAttribute('id', String(Math.max(256, idValue)));
      sldId.setAttributeNS(rNs, 'r:id', `rId${i + 2}`);
      sldIdLst.appendChild(sldId);
    }

    let sldSz = doc.getElementsByTagName(`${prefix}:sldSz`)[0] as Element | undefined;
    if (!sldSz) {
      sldSz = doc.getElementsByTagName('p:sldSz')[0] as Element | undefined;
    }
    if (!sldSz) {
      sldSz = doc.createElementNS(pNs, `${prefix}:sldSz`);
      root.appendChild(sldSz);
    }
    sldSz.setAttribute('cx', String(cx));
    sldSz.setAttribute('cy', String(cy));

    return this.serializeXml(doc);
  }

  private patchPresentationRelsMinimal(existingXml: string, slideCount: number): string {
    const parser = new DOMParser();
    const doc = parser.parseFromString(existingXml, 'text/xml');
    const root = doc.documentElement;
    if (!root || root.tagName === 'parsererror') {
      return this.buildPresentationRels(slideCount);
    }

    const ns = root.namespaceURI || 'http://schemas.openxmlformats.org/package/2006/relationships';
    const slideType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
    const existingRelNodes = Array.from(root.getElementsByTagName('Relationship'));
    for (const rel of existingRelNodes) {
      if ((rel.getAttribute('Type') ?? '') === slideType) {
        rel.parentNode?.removeChild(rel);
      }
    }

    for (let i = 0; i < slideCount; i++) {
      const rel = doc.createElementNS(ns, 'Relationship');
      rel.setAttribute('Id', `rId${i + 2}`);
      rel.setAttribute('Type', slideType);
      rel.setAttribute('Target', `slides/slide${i + 1}.xml`);
      root.appendChild(rel);
    }

    return this.serializeXml(doc);
  }

  private patchContentTypesMinimal(existingXml: string, slideCount: number, notesSlideIndices: number[] = []): string {
    const parser = new DOMParser();
    const doc = parser.parseFromString(existingXml, 'text/xml');
    const root = doc.documentElement;
    if (!root || root.tagName === 'parsererror') {
      return CONTENT_TYPES(slideCount, notesSlideIndices);
    }

    const ns = root.namespaceURI || 'http://schemas.openxmlformats.org/package/2006/content-types';
    const existingOverrides = Array.from(root.getElementsByTagName('Override'));
    for (const ov of existingOverrides) {
      const partName = ov.getAttribute('PartName') ?? '';
      if (/^\/ppt\/slides\/slide\d+\.xml$/i.test(partName)) {
        ov.parentNode?.removeChild(ov);
      }
    }

    for (let i = 0; i < slideCount; i++) {
      const ov = doc.createElementNS(ns, 'Override');
      ov.setAttribute('PartName', `/ppt/slides/slide${i + 1}.xml`);
      ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
      root.appendChild(ov);
    }

    for (const n of notesSlideIndices) {
      // Only add if not already present
      const partName = `/ppt/notesSlides/notesSlide${n}.xml`;
      const already = Array.from(root.getElementsByTagName('Override')).some(
        ov => ov.getAttribute('PartName') === partName
      );
      if (!already) {
        const ov = doc.createElementNS(ns, 'Override');
        ov.setAttribute('PartName', partName);
        ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml');
        root.appendChild(ov);
      }
    }

    return this.serializeXml(doc);
  }

  private serializeXml(doc: Document): string {
    const xml = new XMLSerializer().serializeToString(doc);
    return xml.startsWith('<?xml')
      ? xml
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`;
  }

  // ─── Presentation XML ────────────────────────────────────────────────────

  private buildPresentationXML(slideCount: number, cx: number, cy: number): string {
    const sldIds = Array.from({ length: slideCount }, (_, i) =>
      `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`
    ).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIds}</p:sldIdLst>
  <p:sldSz cx="${cx}" cy="${cy}" type="screen16x9"/>
  <p:notesSz cx="${cy}" cy="${cx}"/>
</p:presentation>`;
  }

  private buildPresentationRels(slideCount: number): string {
    const slideRels = Array.from({ length: slideCount }, (_, i) =>
      `  <Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    ).join('\n');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
${slideRels}
</Relationships>`;
  }

  // ─── Slide XML ───────────────────────────────────────────────────────────

  private async buildSlideXML(
    slide: ParsedSlide,
    slideIndex: number,
    imageMap: Map<string, { id: string; ext: string; data: Blob }>,
  ): Promise<{ xml: string; rels: string }> {
    const cx = slide.slideSize?.cx ?? 9144000;
    const cy = slide.slideSize?.cy ?? 5143500;

    const localImageRels = new Map<string, string>(); // src url → rId
    let rIdCounter = 2;

    // Pre-collect images for this slide
    for (const shape of slide.shapes) {
      if ((shape as ShapeBase).layer === 'master' || (shape as ShapeBase).layer === 'layout') continue;
      if (shape.type === 'picture') {
        const src = (shape as PictureShape).src;
        if (src && !localImageRels.has(src)) {
          const imgInfo = await this.tryFetchImage(src, imageMap);
          if (imgInfo) {
            const rId = `rId${rIdCounter++}`;
            localImageRels.set(src, rId);
          }
        }
      }
    }

    // Serialize shapes
    const shapesXml = slide.shapes
      .filter((s) => (s as ShapeBase).layer === 'slide' || !(s as ShapeBase).layer)
      .map((s, idx) => this.serializeShape(s, idx + 2, cx, cy, localImageRels))
      .filter(Boolean)
      .join('\n');

    const bgXml = this.serializeBackground(slide.background);

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    ${bgXml}
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="0" y="0"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm>
      </p:grpSpPr>
      ${shapesXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

    // Build rels for this slide
    const relsLines: string[] = [
      `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`,
    ];
    for (const [src, rId] of localImageRels) {
      const imgInfo = await this.tryFetchImage(src, imageMap);
      if (imgInfo) {
        relsLines.push(
          `  <Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${imgInfo.id}.${imgInfo.ext}"/>`
        );
      }
    }
    if (slide.speakerNotes) {
      relsLines.push(
        `  <Relationship Id="rId${rIdCounter++}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${slideIndex + 1}.xml"/>`
      );
    }
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${relsLines.join('\n')}
</Relationships>`;

    return { xml: slideXml, rels: relsXml };
  }

  // ─── Notes Slide XML ─────────────────────────────────────────────────────

  private buildNotesSlideXML(text: string, slideIndex: number): string {
    const paragraphs = text.split('\n').map(line =>
      line
        ? `        <a:p><a:r><a:t>${esc(line)}</a:t></a:r></a:p>`
        : `        <a:p><a:endParaRPr/></a:p>`
    ).join('\n');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6858000" cy="4457450"/><a:chOff x="0" y="0"/><a:chExt cx="6858000" cy="4457450"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
${paragraphs}
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`;
  }

  private buildNotesSlideRels(slideIndex: number): string {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${slideIndex}.xml"/>
</Relationships>`;
  }

  // ─── Background ──────────────────────────────────────────────────────────

  private serializeBackground(bg: Background | null): string {
    if (!bg || bg.type === null) return '';

    let bgPrContent = '';
    if (bg.type === 'solid' && bg.color) {
      bgPrContent = `<a:solidFill><a:srgbClr val="${hexToOOXML(bg.color)}"/></a:solidFill>`;
    } else if (bg.type === 'gradient' && bg.gradient) {
      const stops = (bg.gradient.stops ?? []).map((s, i) =>
        `<a:gs pos="${Math.round(s.position * 1000)}"><a:srgbClr val="${hexToOOXML(s.color)}"/></a:gs>`
      ).join('');
      const angle = Math.round((bg.gradient.angle ?? 0) * 60000);
      bgPrContent = `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="${angle}" scaled="0"/></a:gradFill>`;
    }

    if (!bgPrContent) return '';
    return `<p:bg><p:bgPr>${bgPrContent}<a:effectLst/></p:bgPr></p:bg>`;
  }

  // ─── Shape type → OOXML preset geometry ──────────────────────────────────

  private static readonly SHAPE_TYPE_TO_PRST: Record<string, string> = {
    rect: 'rect', square: 'rect',
    roundRect: 'roundRect', roundSquare: 'roundRect',
    ellipse: 'ellipse', circle: 'ellipse',
    triangle: 'isoscelesTriangle', rightTriangle: 'rtTriangle',
    parallelogram: 'parallelogram', trapezoid: 'trapezoid', diamond: 'diamond',
    pentagon: 'pentagon', hexagon: 'hexagon', heptagon: 'heptagon', octagon: 'octagon',
    star4: 'star4', star5: 'star5', star6: 'star6', star7: 'star7', star8: 'star8',
    star10: 'star10', star12: 'star12', star16: 'star16', star24: 'star24', star32: 'star32',
    arrow: 'arrow', rightArrow: 'rightArrow', leftArrow: 'leftArrow',
    upArrow: 'upArrow', downArrow: 'downArrow',
    leftRightArrow: 'leftRightArrow', upDownArrow: 'upDownArrow', quadArrow: 'quadArrow',
    curvedUpArrow: 'curvedUpArrow', curvedDownArrow: 'curvedDownArrow',
    curvedLeftArrow: 'curvedLeftArrow', curvedRightArrow: 'curvedRightArrow',
    heart: 'heart', lightning: 'lightningBolt', sun: 'sun', moon: 'moon', cloud: 'cloud',
    speechBubble: 'speechBubble', speechBubbleOval: 'speechBubbleOval',
    calloutRect: 'calloutRectangle', calloutRoundRect: 'calloutRoundRect', calloutOval: 'calloutOval',
    flowChartProcess: 'flowChartProcess', flowChartDecision: 'flowChartDecision',
    flowChartInputOutput: 'flowChartInputOutput', flowChartTerminator: 'flowChartTerminator',
    flowChartData: 'flowChartData', flowChartDocument: 'flowChartDocument',
    flowChartMultidocument: 'flowChartMultidocument',
    flowChartPredefinedProcess: 'flowChartPredefinedProcess',
    flowChartOffPage: 'flowChartOffPageConnector', flowChartMerge: 'flowChartMerge',
    flowChartExtract: 'flowChartExtract', flowChartOr: 'flowChartOr',
    flowChartSum: 'flowChartSum', flowChartSort: 'flowChartSort',
    flowChartManualInput: 'flowChartManualInput', flowChartDelay: 'flowChartDelay',
    cube: 'cube', cylinder: 'cylinder', sphere: 'sphere', cone: 'cone',
    pyramid: 'pyramid', tetrahedron: 'tetrahedron', octahedron: 'octahedron',
    blockArcRight: 'blockArcRight', blockArcLeft: 'blockArcLeft',
    blockArcUp: 'blockArcUp', blockArcDown: 'blockArcDown',
    ribbon: 'ribbon', ribbon2: 'ribbon2', doubleWave: 'doubleWave',
    chevron: 'chevron', chevronRight: 'chevronRight',
    actionHome: 'actionButtonHome', actionHelp: 'actionButtonHelp',
    actionInfo: 'actionButtonInformation', actionSound: 'actionButtonSound',
    actionMovie: 'actionButtonMovie', actionDocument: 'actionButtonDocument',
    actionReturn: 'actionButtonReturn', actionForward: 'actionButtonForward',
    explosion16: 'explosion1', explosion32: 'explosion2',
    plus: 'plus',
  };

  // ─── Shape serialization ─────────────────────────────────────────────────

  private serializeShape(
    shape: AnyShape,
    id: number,
    slideCx: number,
    slideCy: number,
    imageRels: Map<string, string>,
  ): string {
    const s = shape as ShapeBase;
    const xEMU = s.xEMU ?? Math.round((s.x / 100) * slideCx);
    const yEMU = s.yEMU ?? Math.round((s.y / 100) * slideCy);
    const cxEMU = s.cxEMU ?? Math.round((s.width / 100) * slideCx);
    const cyEMU = s.cyEMU ?? Math.round((s.height / 100) * slideCy);
    const rot = s.rotation ? `rot="${Math.round(s.rotation * 60000)}"` : '';
    const flipH = s.flipH ? ' flipH="1"' : '';
    const flipV = s.flipV ? ' flipV="1"' : '';

    const xfrm = `<a:xfrm ${rot}${flipH}${flipV}><a:off x="${xEMU}" y="${yEMU}"/><a:ext cx="${cxEMU}" cy="${cyEMU}"/></a:xfrm>`;

    if (shape.type === 'picture') {
      return this.serializePicture(shape as PictureShape, id, xfrm, imageRels);
    }

    if (shape.type === 'diagram') {
      return this.serializeDiagram(shape as DiagramShape, id, slideCx, slideCy);
    }

    if (shape.type === 'table') {
      return this.serializeTable(shape as TableShape, id, xEMU, yEMU, cxEMU, cyEMU);
    }

    if (
      shape.type === 'line' || shape.type === 'straightConnector1' ||
      shape.type === 'bentConnector2' || shape.type === 'bentConnector3' ||
      shape.type === 'bentConnector4' || shape.type === 'bentConnector5' ||
      shape.type === 'curvedConnector2' || shape.type === 'curvedConnector3' ||
      shape.type === 'curvedConnector4' || shape.type === 'curvedConnector5'
    ) {
      return this.serializeLine(shape as LineShape, id, xfrm);
    }

    // chart and video shapes cannot be fully serialized from parsed data alone
    if (shape.type === 'chart' || shape.type === 'video') return '';

    return this.serializeTextShape(s, id, xfrm);
  }

  /**
   * Serialize a DiagramShape as a PPTX group element containing individual
   * rectangle shapes for each node. This preserves the visual layout for
   * round-trip PPTX files even though it doesn't regenerate smart-art XML.
   */
  private serializeDiagram(shape: DiagramShape, baseId: number, slideCx: number, slideCy: number): string {
    const s = shape as ShapeBase;
    const gxEMU = Math.round((s.x / 100) * slideCx);
    const gyEMU = Math.round((s.y / 100) * slideCy);
    const gcxEMU = Math.round((s.width / 100) * slideCx);
    const gcyEMU = Math.round((s.height / 100) * slideCy);

    const color = shape.accentColor?.replace('#', '') ?? '3b82f6';

    // Flatten nodes (only root-level for list/process/cycle; all for hierarchy)
    const nodes = shape.nodes ?? [];
    const n = Math.max(nodes.length, 1);
    const spacing = 0.04; // 4% gap between boxes

    const childShapes: string[] = [];
    let shapeIdCounter = baseId + 1;

    if (shape.diagramType === 'hierarchy') {
      // Render as a flat vertical+horizontal arrangement
      const roots = nodes.filter(nd => !nd.parentId || !nodes.find(x => x.id === nd.parentId));
      const children = nodes.filter(nd => roots.find(r => r.id === nd.parentId));

      const rootBoxCx = Math.round(gcxEMU * 0.5);
      const rootBoxCy = Math.round(gcyEMU * 0.25);
      const rootXOff = Math.round((gcxEMU - rootBoxCx) / 2);

      roots.forEach((nd, ri) => {
        const xOff = rootXOff + ri * (rootBoxCx + Math.round(gcxEMU * 0.05));
        const xfrm = `<a:xfrm><a:off x="${gxEMU + xOff}" y="${gyEMU}"/><a:ext cx="${rootBoxCx}" cy="${rootBoxCy}"/></a:xfrm>`;
        childShapes.push(this.diagNodeShape(shapeIdCounter++, xfrm, nd.text, color));
      });

      const childCx = Math.round(gcxEMU / Math.max(children.length, 1) - gcxEMU * spacing);
      const childCy = Math.round(gcyEMU * 0.25);
      const childY = gyEMU + rootBoxCy + Math.round(gcyEMU * 0.2);
      children.forEach((nd, ci) => {
        const xOff = Math.round(ci * (childCx + gcxEMU * spacing));
        const xfrm = `<a:xfrm><a:off x="${gxEMU + xOff}" y="${childY}"/><a:ext cx="${childCx}" cy="${childCy}"/></a:xfrm>`;
        const lightColor = 'bfdbfe';
        childShapes.push(this.diagNodeShape(shapeIdCounter++, xfrm, nd.text, lightColor, '#1e293b'));
      });
    } else {
      // list / process / cycle — evenly distribute boxes
      nodes.forEach((nd, i) => {
        let xOff: number, yOff: number, boxCx: number, boxCy: number;
        if (shape.diagramType === 'process') {
          // Horizontal row
          const totalSpacing = spacing * (n - 1);
          const boxFraction = (1 - totalSpacing) / n;
          xOff = Math.round(i * (boxFraction + spacing) * gcxEMU);
          yOff = Math.round(gcyEMU * 0.2);
          boxCx = Math.round(boxFraction * gcxEMU);
          boxCy = Math.round(gcyEMU * 0.6);
        } else {
          // Vertical stack (list / cycle treated as list in PPTX)
          const totalSpacing = spacing * (n - 1);
          const boxFraction = (1 - totalSpacing) / n;
          xOff = Math.round(gcxEMU * 0.05);
          yOff = Math.round(i * (boxFraction + spacing) * gcyEMU);
          boxCx = Math.round(gcxEMU * 0.9);
          boxCy = Math.round(boxFraction * gcyEMU);
        }
        const lightness = i * 20;
        const lightColor = lightenHexForPptx(color, lightness);
        const xfrm = `<a:xfrm><a:off x="${gxEMU + xOff}" y="${gyEMU + yOff}"/><a:ext cx="${boxCx}" cy="${boxCy}"/></a:xfrm>`;
        childShapes.push(this.diagNodeShape(shapeIdCounter++, xfrm, nd.text, lightColor));
      });
    }

    const grpXfrm = `<a:xfrm><a:off x="${gxEMU}" y="${gyEMU}"/><a:ext cx="${gcxEMU}" cy="${gcyEMU}"/><a:chOff x="${gxEMU}" y="${gyEMU}"/><a:chExt cx="${gcxEMU}" cy="${gcyEMU}"/></a:xfrm>`;

    return `<p:grpSp>
  <p:nvGrpSpPr>
    <p:cNvPr id="${baseId}" name="${esc(shape.name ?? 'Diagram')}"/>
    <p:cNvGrpSpPr/>
    <p:nvPr/>
  </p:nvGrpSpPr>
  <p:grpSpPr>
    ${grpXfrm}
  </p:grpSpPr>
  ${childShapes.join('\n  ')}
</p:grpSp>`;
  }

  private diagNodeShape(id: number, xfrm: string, text: string, fillHex: string, textColor = '#ffffff'): string {
    const textColorHex = textColor.replace('#', '');
    return `<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="${id}" name="DiagNode${id}"/>
    <p:cNvSpPr txBox="0"><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    ${xfrm}
    <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr anchor="ctr" wrap="square"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:r><a:rPr lang="en-US" sz="1200" b="1" dirty="0"><a:solidFill><a:srgbClr val="${textColorHex}"/></a:solidFill></a:rPr><a:t>${esc(text)}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>`;
  }

  private serializeLine(shape: LineShape, id: number, xfrm: string): string {
    const strokeXml = this.serializeStroke(shape);
    const name = esc(shape.name ?? `Connector ${id}`);
    const lineType = shape.type === 'line' ? 'straightConnector1' : shape.type;
    return `<p:cxnSp>
  <p:nvCxnSpPr>
    <p:cNvPr id="${id}" name="${name}"/>
    <p:cNvCxnSpPr/>
    <p:nvPr/>
  </p:nvCxnSpPr>
  <p:spPr>
    ${xfrm}
    <a:prstGeom prst="${lineType}"><a:avLst/></a:prstGeom>
    <a:noFill/>
    ${strokeXml}
  </p:spPr>
</p:cxnSp>`;
  }

  private serializeTable(shape: TableShape, id: number, xEMU: number, yEMU: number, cxEMU: number, cyEMU: number): string {
    const name = esc(shape.name ?? `Table ${id}`);
    const totalColPct = shape.columnWidths.reduce((s, w) => s + w, 0) || 100;
    const totalRowPct = shape.rowHeights.reduce((s, h) => s + h, 0) || 100;

    const gridCols = shape.columnWidths
      .map(w => `<a:gridCol w="${Math.round((w / totalColPct) * cxEMU)}"/>`)
      .join('');

    const rows = shape.rows.map((row, ri) => {
      const rowH = Math.round(((shape.rowHeights[ri] ?? 100 / shape.rows.length) / totalRowPct) * cyEMU);
      const cells = row.cells.map(cell => this.serializeTableCell(cell)).join('');
      return `<a:tr h="${rowH}">${cells}</a:tr>`;
    }).join('');

    return `<p:graphicFrame>
  <p:nvGraphicFramePr>
    <p:cNvPr id="${id}" name="${name}"/>
    <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm>
    <a:off x="${xEMU}" y="${yEMU}"/>
    <a:ext cx="${cxEMU}" cy="${cyEMU}"/>
  </p:xfrm>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
      <a:tbl>
        <a:tblPr/>
        <a:tblGrid>${gridCols}</a:tblGrid>
        ${rows}
      </a:tbl>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>`;
  }

  private serializeTableCell(cell: TableCell): string {
    const txBody = cell.text
      ? `<a:txBody><a:bodyPr/><a:lstStyle/>${this.serializeTextBody(cell.text)}</a:txBody>`
      : `<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>`;

    const fillXml = cell.fill && cell.fill !== 'none'
      ? `<a:solidFill><a:srgbClr val="${hexToOOXML(typeof cell.fill === 'string' ? cell.fill : (cell.fill as any).color ?? '#FFFFFF')}"/></a:solidFill>`
      : '<a:noFill/>';

    const borderLine = (b?: { color?: string | null; width?: number } | null) =>
      b?.color ? `<a:ln w="${Math.round((b.width ?? 1) * 12700)}"><a:solidFill><a:srgbClr val="${hexToOOXML(b.color)}"/></a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>';

    const tcPr = `<a:tcPr>${fillXml}${borderLine(cell.borders.left)}${borderLine(cell.borders.right)}${borderLine(cell.borders.top)}${borderLine(cell.borders.bottom)}</a:tcPr>`;
    const gridSpan = cell.colSpan > 1 ? ` gridSpan="${cell.colSpan}"` : '';
    const rowSpan = cell.rowSpan > 1 ? ` rowSpan="${cell.rowSpan}"` : '';
    return `<a:tc${gridSpan}${rowSpan}>${txBody}${tcPr}</a:tc>`;
  }

  private serializeTextShape(shape: ShapeBase, id: number, xfrm: string): string {
    const fillXml = this.serializeFill(shape);
    const strokeXml = this.serializeStroke(shape);
    const bodyPrXml = this.serializeBodyProps(shape);
    const textXml = shape.text ? this.serializeTextBody(shape.text) : '<a:lstStyle/>';

    const name = esc(shape.name ?? `Shape ${id}`);
    const prst = PPTXSerializer.SHAPE_TYPE_TO_PRST[shape.type] ?? 'rect';
    const cornerAdj = (prst === 'roundRect' && shape.cornerRadius != null)
      ? `<a:adj val="${Math.round(shape.cornerRadius * 200000)}"/>`
      : '';
    const geom = `<a:prstGeom prst="${prst}"><a:avLst>${cornerAdj}</a:avLst></a:prstGeom>`;

    return `<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="${id}" name="${name}"/>
    <p:cNvSpPr txBox="1"><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    ${xfrm}
    ${geom}
    ${fillXml}
    ${strokeXml}
  </p:spPr>
  <p:txBody>
    ${bodyPrXml}
    <a:lstStyle/>
    ${textXml}
  </p:txBody>
</p:sp>`;
  }

  private serializePicture(shape: PictureShape, id: number, xfrm: string, imageRels: Map<string, string>): string {
    const rId = shape.src ? (imageRels.get(shape.src) ?? 'rId99') : 'rId99';
    const name = esc(shape.name ?? `Picture ${id}`);
    return `<p:pic>
  <p:nvPicPr>
    <p:cNvPr id="${id}" name="${name}"/>
    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
    <p:nvPr/>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="${rId}"/>
    <a:stretch><a:fillRect/></a:stretch>
  </p:blipFill>
  <p:spPr>
    ${xfrm}
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
  </p:spPr>
</p:pic>`;
  }

  // ─── Fill / stroke helpers ───────────────────────────────────────────────

  private serializeFill(shape: ShapeBase): string {
    const fill = shape.fill;
    if (!fill || fill === 'none') return '<a:noFill/>';
    if (typeof fill === 'string') {
      return `<a:solidFill><a:srgbClr val="${hexToOOXML(fill)}"/></a:solidFill>`;
    }
    if (fill.type === 'solid') {
      const alpha = fill.opacity < 1 ? `<a:alpha val="${Math.round(fill.opacity * 100000)}"/>` : '';
      return `<a:solidFill><a:srgbClr val="${hexToOOXML(fill.color)}">${alpha}</a:srgbClr></a:solidFill>`;
    }
    if (fill.type === 'gradient' && fill.gradient) {
      const stops = fill.gradient.stops.map(s =>
        `<a:gs pos="${Math.round(s.position * 1000)}"><a:srgbClr val="${hexToOOXML(s.color)}"/></a:gs>`
      ).join('');
      const angle = Math.round((fill.gradient.angle ?? 0) * 60000);
      return `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="${angle}" scaled="0"/></a:gradFill>`;
    }
    return '<a:noFill/>';
  }

  private serializeStroke(shape: ShapeBase): string {
    if (!shape.stroke || shape.stroke === 'none') return '<a:ln><a:noFill/></a:ln>';
    const w = Math.round((shape.strokeWidth ?? 1) * EMU_PER_PT);
    const dashVal = shape.strokeDash && shape.strokeDash !== 'solid' ? shape.strokeDash : 'solid';
    return `<a:ln w="${w}"><a:solidFill><a:srgbClr val="${hexToOOXML(shape.stroke)}"/></a:solidFill><a:prstDash val="${dashVal}"/></a:ln>`;
  }

  private serializeBodyProps(shape: ShapeBase): string {
    const wrap = shape.textWrap === false ? 'none' : 'square';
    const vAlign = shape.textVAlign === 'bottom' ? 'b' : shape.textVAlign === 'middle' ? 'ctr' : 't';
    return `<a:bodyPr wrap="${wrap}" anchor="${vAlign}"/>`;
  }

  // ─── Text body ───────────────────────────────────────────────────────────

  private serializeTextBody(text: TextContent): string {
    if (!text?.paragraphs?.length) return '<a:p/>';
    return text.paragraphs.map(para => this.serializeParagraph(para)).join('\n');
  }

  private serializeParagraph(runs: TextRun[]): string {
    if (!runs.length) return '<a:p/>';
    const meta = runs[0];
    const algn = meta.align === 'center' ? 'ctr' : meta.align === 'right' ? 'r' : meta.align === 'justify' ? 'just' : 'l';
    const pPr = `<a:pPr algn="${algn}"/>`;
    const runsXml = runs.map(r => this.serializeRun(r)).join('');
    return `<a:p>${pPr}${runsXml}</a:p>`;
  }

  private serializeRun(run: TextRun): string {
    const b = run.bold ? ' b="1"' : '';
    const i = run.italic ? ' i="1"' : '';
    const u = run.underline ? ' u="sng"' : '';
    const strike = run.strikethrough ? ' strike="sngStrike"' : '';
    const sz = run.fontSize ? ` sz="${Math.round(run.fontSize * 100)}"` : '';
    const lang = ' lang="en-US"';
    let colorXml = '';
    if (run.color) {
      colorXml = `<a:solidFill><a:srgbClr val="${hexToOOXML(run.color)}"/></a:solidFill>`;
    }
    let fontXml = '';
    if (run.fontFamily) {
      fontXml = `<a:latin typeface="${esc(run.fontFamily)}"/>`;
    }
    const rPr = `<a:rPr${lang}${sz}${b}${i}${u}${strike}>${colorXml}${fontXml}</a:rPr>`;
    return `<a:r>${rPr}<a:t>${esc(run.text)}</a:t></a:r>`;
  }

  // ─── Image fetching ──────────────────────────────────────────────────────

  private async tryFetchImage(
    src: string,
    imageMap: Map<string, { id: string; ext: string; data: Blob }>,
  ): Promise<{ id: string; ext: string; data: Blob } | null> {
    if (imageMap.has(src)) return imageMap.get(src)!;

    try {
      const response = await fetch(src);
      if (!response.ok) return null;
      const blob = await response.blob();
      const ext = this.blobExtension(blob.type, src);
      const id = `img${imageMap.size + 1}`;
      const info = { id, ext, data: blob };
      imageMap.set(src, info);
      return info;
    } catch {
      return null;
    }
  }

  private blobExtension(mimeType: string, src: string): string {
    const mimeMap: Record<string, string> = {
      'image/jpeg': 'jpg', 'image/png': 'png', 'image/gif': 'gif',
      'image/svg+xml': 'svg', 'image/webp': 'webp',
    };
    if (mimeMap[mimeType]) return mimeMap[mimeType];
    const m = src.match(/\.(jpg|jpeg|png|gif|svg|webp)(\?|$)/i);
    return m?.[1]?.toLowerCase() ?? 'png';
  }
}
