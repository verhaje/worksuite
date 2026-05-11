import type { DiagramNode, DiagramType } from '../../types';

// ── Layout uniqueName keyword → diagram type ──────────────────────────────

const HIERARCHY_HINTS = ['hierarch', 'orgchart', 'org chart', 'organization', 'tree', 'subordinate', 'pyramid'];
const CYCLE_HINTS     = ['cycle', 'wheel', 'radial', 'circular', 'gear', 'spider'];
const PROCESS_HINTS   = ['process', 'flow', 'step', 'arrow', 'funnel', 'chevron', 'equation', 'timeline', 'bending'];
// list is the fallback

/** Parses SmartArt (dgm:*) XML documents produced by the PPTX format. */
export class SmartArtParser {
    /**
     * Extract all content nodes from a dgm:dataModel XML document.
     * Skips meta-nodes (doc, parTrans, sibTrans, pres*) and empty text nodes.
     * Populates parentId and level for hierarchy support.
     */
    parseDataModel(doc: Document): DiagramNode[] {
        const SKIP_TYPES = new Set(['doc', 'parTrans', 'sibTrans', 'pres', 'presParTrans', 'presSibTrans']);

        // ── Collect nodes ──────────────────────────────────────────────────
        const nodeMap = new Map<string, DiagramNode>();

        for (const pt of Array.from(doc.getElementsByTagName('dgm:pt'))) {
            const type = pt.getAttribute('type') ?? 'node';
            if (SKIP_TYPES.has(type)) continue;

            const id = pt.getAttribute('modelId') ?? '';
            if (!id) continue;

            // Text lives in <dgm:t> → <a:p> → <a:r> → <a:t>
            const tEl = pt.getElementsByTagName('dgm:t')[0];
            const texts = tEl ? Array.from(tEl.getElementsByTagName('a:t')) : [];
            const text = texts.map(t => t.textContent ?? '').join('').trim();
            if (!text) continue;

            nodeMap.set(id, { id, text, parentId: null });
        }

        // ── Build parent-child relationships ───────────────────────────────
        for (const cxn of Array.from(doc.getElementsByTagName('dgm:cxn'))) {
            const type = cxn.getAttribute('type') ?? 'parOf';
            if (type !== 'parOf') continue;
            const srcId  = cxn.getAttribute('srcId')  ?? '';
            const destId = cxn.getAttribute('destId') ?? '';
            const child  = nodeMap.get(destId);
            if (child && nodeMap.has(srcId)) {
                child.parentId = srcId;
            }
        }

        // ── Assign depth levels ────────────────────────────────────────────
        const levelCache = new Map<string, number>();
        const getLevel = (id: string, visited = new Set<string>()): number => {
            if (levelCache.has(id)) return levelCache.get(id)!;
            if (visited.has(id)) return 0; // cycle guard
            visited.add(id);
            const node = nodeMap.get(id);
            if (!node || !node.parentId || !nodeMap.has(node.parentId)) {
                levelCache.set(id, 0);
                return 0;
            }
            const depth = 1 + getLevel(node.parentId, visited);
            levelCache.set(id, depth);
            return depth;
        };

        const nodes = Array.from(nodeMap.values());
        for (const node of nodes) node.level = getLevel(node.id);
        return nodes;
    }

    /**
     * Detect the diagram layout type from the dgm:layoutDef XML document.
     * Uses the `uniqueName` attribute on the root element, falling back to 'list'.
     */
    detectLayoutType(layoutDoc: Document): DiagramType {
        const root = layoutDoc.documentElement;
        const raw = (
            root.getAttribute('uniqueName') ??
            root.getAttribute('name') ??
            ''
        ).toLowerCase();

        for (const hint of HIERARCHY_HINTS) if (raw.includes(hint)) return 'hierarchy';
        for (const hint of CYCLE_HINTS)     if (raw.includes(hint)) return 'cycle';
        for (const hint of PROCESS_HINTS)   if (raw.includes(hint)) return 'process';
        return 'list';
    }
}
