import JSZip from 'jszip';
import { describe, it, expect } from 'vitest';
import { SmartArtParser } from '../../src/slides/parsers/pptx/smartart-parser';
import { DiagramRenderer } from '../../src/slides/renderers/diagram-renderer';
import { addDiagram } from '../../src/slides/edit/SlideOperations';
import { PPTXSerializer } from '../../src/slides/export/PPTXSerializer';
import type { ParsedSlide, DiagramShape, DiagramType } from '../../src/slides/types';

// ─── helpers ────────────────────────────────────────────────────────────────

function makeDoc(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'text/xml');
}

function blankSlide(): ParsedSlide {
  return {
    background: { type: null, color: '#ffffff', gradient: null, image: null },
    shapes: [],
    layoutPath: '',
    textStyles: null,
    masterPath: '',
    slideSize: { cx: 9144000, cy: 5143500, ratio: 9144000 / 5143500, invRatio: 5143500 / 9144000 },
    sourceSlidePath: null,
    sourceSlideRelsPath: null,
  };
}

// ─── SmartArtParser — data model ────────────────────────────────────────────

const DATA_XML = `<?xml version="1.0" encoding="UTF-8"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="{DOC}" type="doc"/>
    <dgm:pt modelId="{A}">
      <dgm:t><a:p><a:r><a:t>Alpha</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="{B}">
      <dgm:t><a:p><a:r><a:t>Beta</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="{C}">
      <dgm:t><a:p><a:r><a:t>Gamma</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="{EMPTY}" type="node"/>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn type="parOf" srcId="{A}" destId="{B}"/>
    <dgm:cxn type="parOf" srcId="{A}" destId="{C}"/>
  </dgm:cxnLst>
</dgm:dataModel>`;

describe('SmartArtParser — parseDataModel()', () => {
  const parser = new SmartArtParser();

  it('extracts text nodes, skips doc and empty nodes', () => {
    const doc = makeDoc(DATA_XML);
    const nodes = parser.parseDataModel(doc);
    expect(nodes.map(n => n.text).sort()).toEqual(['Alpha', 'Beta', 'Gamma']);
  });

  it('assigns parentId from cxnLst parOf connections', () => {
    const doc = makeDoc(DATA_XML);
    const nodes = parser.parseDataModel(doc);
    const nodeMap = new Map(nodes.map(n => [n.text, n]));
    expect(nodeMap.get('Beta')?.parentId).toBe('{A}');
    expect(nodeMap.get('Gamma')?.parentId).toBe('{A}');
    expect(nodeMap.get('Alpha')?.parentId).toBeFalsy();
  });

  it('computes depth levels correctly', () => {
    const doc = makeDoc(DATA_XML);
    const nodes = parser.parseDataModel(doc);
    const nodeMap = new Map(nodes.map(n => [n.text, n]));
    expect(nodeMap.get('Alpha')?.level).toBe(0);
    expect(nodeMap.get('Beta')?.level).toBe(1);
    expect(nodeMap.get('Gamma')?.level).toBe(1);
  });

  it('returns empty array for dataModel with no text nodes', () => {
    const emptyXml = `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
      <dgm:ptLst><dgm:pt modelId="{D}" type="doc"/></dgm:ptLst>
    </dgm:dataModel>`;
    const nodes = parser.parseDataModel(makeDoc(emptyXml));
    expect(nodes).toHaveLength(0);
  });
});

// ─── SmartArtParser — layout type detection ──────────────────────────────────

describe('SmartArtParser — detectLayoutType()', () => {
  const parser = new SmartArtParser();

  const cases: [string, DiagramType][] = [
    ['orgChart', 'hierarchy'],
    ['Organization Chart', 'hierarchy'],
    ['BasicCycle', 'cycle'],
    ['PhasedProcess', 'process'],
    ['BasicTimeline', 'process'],
    ['VerticalBulletList', 'list'],
    ['SomeUnknownLayout', 'list'],
  ];

  for (const [uniqueName, expected] of cases) {
    it(`detects '${uniqueName}' as '${expected}'`, () => {
      const layoutXml = `<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
        uniqueName="${uniqueName}"/>`;
      expect(parser.detectLayoutType(makeDoc(layoutXml))).toBe(expected);
    });
  }
});

// ─── addDiagram() ────────────────────────────────────────────────────────────

describe('addDiagram()', () => {
  it('adds a DiagramShape to the slide', () => {
    const slide = blankSlide();
    const idx = addDiagram(slide, 'list');
    expect(slide.shapes).toHaveLength(1);
    expect(idx).toBe(0);
    const shape = slide.shapes[0] as DiagramShape;
    expect(shape.type).toBe('diagram');
    expect(shape.diagramType).toBe('list');
  });

  it('creates default nodes for each diagram type', () => {
    const types: DiagramType[] = ['list', 'process', 'hierarchy', 'cycle'];
    for (const t of types) {
      const slide = blankSlide();
      addDiagram(slide, t);
      const shape = slide.shapes[0] as DiagramShape;
      expect(shape.nodes.length).toBeGreaterThan(0);
    }
  });

  it('hierarchy diagram gives children a parentId', () => {
    const slide = blankSlide();
    addDiagram(slide, 'hierarchy');
    const shape = slide.shapes[0] as DiagramShape;
    const root = shape.nodes.find(n => !n.parentId);
    const children = shape.nodes.filter(n => n.parentId);
    expect(root).toBeDefined();
    expect(children.length).toBeGreaterThan(0);
    expect(children.every(c => c.parentId === root!.id)).toBe(true);
  });

  it('returns correct index when appending to existing shapes', () => {
    const slide = blankSlide();
    addDiagram(slide, 'list');
    const idx = addDiagram(slide, 'process');
    expect(idx).toBe(1);
    expect(slide.shapes).toHaveLength(2);
  });
});

// ─── DiagramRenderer ─────────────────────────────────────────────────────────

function makeDiagram(type: DiagramType, nodeTexts: string[]): DiagramShape {
  return {
    type: 'diagram',
    diagramType: type,
    nodes: nodeTexts.map((text, i) => ({ id: `n${i}`, text })),
    accentColor: '#3b82f6',
    x: 10, y: 10, width: 80, height: 60,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    fill: 'none',
    stroke: 'none',
    layer: 'slide',
    shapeId: 1,
    zIndex: 10,
  };
}

describe('DiagramRenderer', () => {
  const renderer = new DiagramRenderer();

  it('renders a list diagram with correct node texts', () => {
    const shape = makeDiagram('list', ['Item A', 'Item B', 'Item C']);
    const html = renderer.render(shape, '');
    expect(html).toContain('Item A');
    expect(html).toContain('Item B');
    expect(html).toContain('dgm-list');
  });

  it('renders a process diagram with arrows', () => {
    const shape = makeDiagram('process', ['Step 1', 'Step 2', 'Step 3']);
    const html = renderer.render(shape, '');
    expect(html).toContain('dgm-process');
    expect(html).toContain('Step 1');
    expect(html).toContain('▶');
  });

  it('renders a hierarchy diagram with node boxes', () => {
    const shape = makeDiagram('hierarchy', ['CEO', 'CTO']);
    (shape.nodes[1] as DiagramShape['nodes'][number]).parentId = 'n0';
    const html = renderer.render(shape, '');
    expect(html).toContain('dgm-hierarchy');
    expect(html).toContain('CEO');
  });

  it('renders a cycle diagram', () => {
    const shape = makeDiagram('cycle', ['Plan', 'Do', 'Check', 'Act']);
    const html = renderer.render(shape, '');
    expect(html).toContain('dgm-cycle');
    expect(html).toContain('Plan');
  });

  it('renders empty state when no nodes', () => {
    const shape = makeDiagram('list', []);
    const html = renderer.render(shape, '');
    expect(html).toContain('dgm-empty');
  });

  it('includes the data-shape-idx attribute', () => {
    const shape = makeDiagram('list', ['X']);
    const html = renderer.render(shape, ' data-shape-idx="7" data-shape-id="1"');
    expect(html).toContain('data-shape-idx="7"');
  });

  it('applies correct position styles', () => {
    const shape = makeDiagram('list', ['X']);
    const html = renderer.render(shape, '');
    expect(html).toContain('left:10%');
    expect(html).toContain('top:10%');
    expect(html).toContain('width:80%');
    expect(html).toContain('height:60%');
  });
});

// ─── PPTXSerializer — diagram round-trip ─────────────────────────────────────

describe('PPTXSerializer — diagram', () => {
  it('serializes a list diagram as a p:grpSp group', async () => {
    const slide = blankSlide();
    addDiagram(slide, 'list');
    const serializer = new PPTXSerializer();
    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as ArrayBuffer);
    const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('text');
    expect(slideXml).toContain('p:grpSp');
    expect(slideXml).toContain('First Item');
    expect(slideXml).toContain('Second Item');
  });

  it('serializes a hierarchy diagram with root and child boxes', async () => {
    const slide = blankSlide();
    addDiagram(slide, 'hierarchy');
    const serializer = new PPTXSerializer();
    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as ArrayBuffer);
    const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('text');
    expect(slideXml).toContain('p:grpSp');
    expect(slideXml).toContain('Manager');
  });
});
