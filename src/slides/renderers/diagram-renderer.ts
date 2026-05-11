import type { DiagramShape, DiagramNode, DiagramType } from '../types';

function esc(text: string): string {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

/** Lightens a hex colour toward white by `amount` (0–1). */
function lightenHex(hex: string, amount: number): string {
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    return `rgb(${Math.round(r + (255 - r) * amount)},${Math.round(g + (255 - g) * amount)},${Math.round(b + (255 - b) * amount)})`;
}

/** Converts hex to rgba. */
function hexAlpha(hex: string, alpha: number): string {
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    return `rgba(${r},${g},${b},${alpha})`;
}

/** Renders DiagramShape objects to HTML strings. */
export class DiagramRenderer {
    render(shape: DiagramShape, idxAttr: string): string {
        const s = shape;
        const style = [
            `position:absolute`,
            `left:${s.x}%`,
            `top:${s.y}%`,
            `width:${s.width}%`,
            `height:${s.height}%`,
            `overflow:hidden`,
            `box-sizing:border-box`,
        ].join(';');

        const inner = this.renderByType(shape);
        return `<div class="slide-shape diagram-shape diagram-${shape.diagramType}"${idxAttr} style="${style}">${inner}</div>`;
    }

    private renderByType(shape: DiagramShape): string {
        const nodes = shape.nodes ?? [];
        if (nodes.length === 0) {
            return `<div class="dgm-empty">No diagram data</div>`;
        }
        switch (shape.diagramType) {
            case 'list':      return this.renderList(shape);
            case 'process':   return this.renderProcess(shape);
            case 'hierarchy': return this.renderHierarchy(shape);
            case 'cycle':     return this.renderCycle(shape);
            default:          return this.renderList(shape);
        }
    }

    // ── List ──────────────────────────────────────────────────────────────────

    private renderList(shape: DiagramShape): string {
        const color = shape.accentColor ?? '#3b82f6';
        const items = shape.nodes.map((node, i) => {
            const shade = lightenHex(color, i * 0.06);
            return `<div class="dgm-list-item" style="border-left:3px solid ${shade};">
  <span class="dgm-list-text">${esc(node.text)}</span>
</div>`;
        }).join('');
        return `<div class="dgm-list">${items}</div>`;
    }

    // ── Process (horizontal flow) ─────────────────────────────────────────────

    private renderProcess(shape: DiagramShape): string {
        const color = shape.accentColor ?? '#3b82f6';
        const parts: string[] = [];
        shape.nodes.forEach((node, i) => {
            const shade = lightenHex(color, i * 0.07);
            parts.push(`<div class="dgm-process-box" style="background:${shade};">
  <span class="dgm-process-text">${esc(node.text)}</span>
</div>`);
            if (i < shape.nodes.length - 1) {
                parts.push(`<div class="dgm-process-arrow" aria-hidden="true">▶</div>`);
            }
        });
        return `<div class="dgm-process">${parts.join('')}</div>`;
    }

    // ── Hierarchy (org chart / tree) ──────────────────────────────────────────

    private renderHierarchy(shape: DiagramShape): string {
        const color = shape.accentColor ?? '#3b82f6';

        // Build adjacency map
        type NodeWithChildren = DiagramNode & { children: string[] };
        const nodeMap = new Map<string, NodeWithChildren>();
        for (const n of shape.nodes) nodeMap.set(n.id, { ...n, children: [] });
        const roots: string[] = [];

        for (const n of nodeMap.values()) {
            if (!n.parentId || !nodeMap.has(n.parentId)) {
                roots.push(n.id);
            } else {
                nodeMap.get(n.parentId)!.children.push(n.id);
            }
        }

        const renderNode = (id: string, depth: number): string => {
            const n = nodeMap.get(id);
            if (!n) return '';
            const bg = depth === 0 ? color : lightenHex(color, depth * 0.18);
            const textColor = depth >= 2 ? '#1e293b' : '#ffffff';
            const childrenHtml = n.children.length
                ? `<div class="dgm-hier-children">${n.children.map(c => renderNode(c, depth + 1)).join('')}</div>`
                : '';
            return `<div class="dgm-hier-node">
  <div class="dgm-hier-box" style="background:${bg};color:${textColor};">${esc(n.text)}</div>
  ${childrenHtml}
</div>`;
        };

        const tree = roots.map(id => renderNode(id, 0)).join('');
        return `<div class="dgm-hierarchy">${tree}</div>`;
    }

    // ── Cycle ─────────────────────────────────────────────────────────────────

    private renderCycle(shape: DiagramShape): string {
        const color = shape.accentColor ?? '#3b82f6';
        const n = shape.nodes.length;
        if (n === 0) return '<div class="dgm-cycle"></div>';

        // Place items at equal angles around the circle with CSS custom properties
        const items = shape.nodes.map((node, i) => {
            const deg = Math.round((i / n) * 360);
            const shade = lightenHex(color, i * 0.06);
            return `<div class="dgm-cycle-item" style="--angle:${deg}deg;background:${shade};">
  <span class="dgm-cycle-text">${esc(node.text)}</span>
</div>`;
        }).join('');

        // Centre hub circle using same accent colour (dimmed)
        const hub = `<div class="dgm-cycle-hub" style="background:${hexAlpha(color, 0.15)};border:2px solid ${hexAlpha(color, 0.4)};"></div>`;
        return `<div class="dgm-cycle">${hub}${items}</div>`;
    }

    // ── Static helpers ────────────────────────────────────────────────────────

    /** Returns a concise diagram type label suitable for UI display. */
    static labelFor(type: DiagramType): string {
        switch (type) {
            case 'list':      return 'List';
            case 'process':   return 'Process';
            case 'hierarchy': return 'Hierarchy';
            case 'cycle':     return 'Cycle';
        }
    }

    /** SVG icons for diagram type picker (simple geometric representations). */
    static previewSvg(type: DiagramType): string {
        switch (type) {
            case 'list':
                return `<svg viewBox="0 0 40 40" fill="none" xmlns="http://www.w3.org/2000/svg">
  <rect x="4" y="6" width="32" height="6" rx="2" fill="#3b82f6"/>
  <rect x="4" y="17" width="32" height="6" rx="2" fill="#60a5fa"/>
  <rect x="4" y="28" width="32" height="6" rx="2" fill="#93c5fd"/>
</svg>`;
            case 'process':
                return `<svg viewBox="0 0 60 30" fill="none" xmlns="http://www.w3.org/2000/svg">
  <rect x="1" y="7" width="16" height="16" rx="2" fill="#3b82f6"/>
  <polygon points="19,12 23,15 19,18" fill="#64748b"/>
  <rect x="24" y="7" width="16" height="16" rx="2" fill="#60a5fa"/>
  <polygon points="42,12 46,15 42,18" fill="#64748b"/>
  <rect x="47" y="7" width="12" height="16" rx="2" fill="#93c5fd"/>
</svg>`;
            case 'hierarchy':
                return `<svg viewBox="0 0 60 40" fill="none" xmlns="http://www.w3.org/2000/svg">
  <rect x="20" y="2" width="20" height="11" rx="2" fill="#3b82f6"/>
  <line x1="30" y1="13" x2="30" y2="20" stroke="#94a3b8" stroke-width="1.5"/>
  <line x1="12" y1="20" x2="48" y2="20" stroke="#94a3b8" stroke-width="1.5"/>
  <line x1="12" y1="20" x2="12" y2="27" stroke="#94a3b8" stroke-width="1.5"/>
  <line x1="30" y1="20" x2="30" y2="27" stroke="#94a3b8" stroke-width="1.5"/>
  <line x1="48" y1="20" x2="48" y2="27" stroke="#94a3b8" stroke-width="1.5"/>
  <rect x="3" y="27" width="18" height="11" rx="2" fill="#60a5fa"/>
  <rect x="21" y="27" width="18" height="11" rx="2" fill="#60a5fa"/>
  <rect x="39" y="27" width="18" height="11" rx="2" fill="#60a5fa"/>
</svg>`;
            case 'cycle':
                return `<svg viewBox="0 0 40 40" fill="none" xmlns="http://www.w3.org/2000/svg">
  <circle cx="20" cy="20" r="18" stroke="#3b82f6" stroke-width="2" fill="none"/>
  <rect x="14" y="2" width="12" height="8" rx="2" fill="#3b82f6"/>
  <rect x="30" y="14" width="9" height="8" rx="2" fill="#60a5fa"/>
  <rect x="26" y="30" width="12" height="8" rx="2" fill="#93c5fd"/>
  <rect x="2" y="30" width="12" height="8" rx="2" fill="#bfdbfe"/>
  <rect x="1" y="14" width="9" height="8" rx="2" fill="#dbeafe"/>
</svg>`;
        }
    }
}
