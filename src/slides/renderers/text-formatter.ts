import { FONT_STACKS, getFontStack } from '../../shared/fonts';
import type { TextContent } from '../types';

interface TextRun {
    text: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strikethrough?: boolean;
    superscript?: boolean;
    subscript?: boolean;
    color?: string;
    fontSize?: number;
    fontFamily?: string;
    highlight?: string;
    textTransform?: string;
    shadow?: { offsetX?: number; offsetY?: number; blur?: number; color?: string; opacity?: number };
    glow?: { radius?: number; color?: string; opacity?: number };
}

/** Text formatting, font stacks, and text utilities. */
export class TextFormatter {
    static readonly FONT_MAP: Record<string, string> = FONT_STACKS;

    formatTextElement(textElement: TextContent | string | null, _isTitle = false): string {
        if (!textElement) return '';

        if (typeof textElement === 'string') return this.escapeHtml(textElement);

        if ((textElement as { paragraphs?: TextRun[][] }).paragraphs) {
            return (textElement as { paragraphs: TextRun[][] }).paragraphs.map(paragraph => {
                return paragraph.map(run => {
                    let html = this.escapeHtml(run.text);

                    if (run.bold) html = `<strong>${html}</strong>`;
                    if (run.italic) html = `<em>${html}</em>`;
                    if (run.underline) html = `<u>${html}</u>`;
                    if (run.strikethrough) html = `<s>${html}</s>`;
                    if (run.superscript) html = `<sup>${html}</sup>`;
                    if (run.subscript) html = `<sub>${html}</sub>`;

                    let style = '';
                    if (run.color) style += `color: ${run.color};`;
                    if (run.fontSize) style += `font-size: ${run.fontSize}pt;`;
                    if (run.fontFamily) style += `font-family: ${this.buildFontStack(run.fontFamily)};`;
                    if (run.highlight) style += `background-color: ${run.highlight};`;
                    if (run.textTransform && run.textTransform !== 'none') {
                        if (run.textTransform === 'small-caps') {
                            style += 'font-variant: small-caps;';
                        } else if (run.textTransform === 'uppercase') {
                            style += 'text-transform: uppercase;';
                        }
                    }
                    if (run.shadow) {
                        const s = run.shadow;
                        const opacity = s.opacity !== undefined ? Math.min(1, Math.max(0, s.opacity)) : 1;
                        const shadowColor = opacity < 1
                            ? (() => {
                                const h = (s.color ?? '#000000').replace('#', '').padEnd(6, '0');
                                const r = parseInt(h.substring(0, 2), 16) || 0;
                                const g = parseInt(h.substring(2, 4), 16) || 0;
                                const b = parseInt(h.substring(4, 6), 16) || 0;
                                return `rgba(${r},${g},${b},${Math.round(opacity * 100) / 100})`;
                            })()
                            : (s.color ?? '#000');
                        style += `text-shadow: ${s.offsetX ?? 0}px ${s.offsetY ?? 0}px ${s.blur ?? 0}px ${shadowColor};`;
                    }

                    if (run.glow) {
                        const g = run.glow;
                        const r = g.radius ?? 0;
                        const opacity = g.opacity !== undefined ? Math.min(1, Math.max(0, g.opacity)) : 1;
                        const h = (g.color ?? '#000000').replace('#', '').padEnd(6, '0');
                        const rv = parseInt(h.substring(0, 2), 16) || 0;
                        const gv = parseInt(h.substring(2, 4), 16) || 0;
                        const bv = parseInt(h.substring(4, 6), 16) || 0;
                        const glowColor = `rgba(${rv},${gv},${bv},${Math.round(opacity * 100) / 100})`;
                        style += `text-shadow: 0 0 ${r}px ${glowColor}, 0 0 ${r * 2}px ${glowColor};`;
                    }

                    if (style) html = `<span style="${style}">${html}</span>`;
                    return html;
                }).join('');
            }).join('<br>');
        }

        return '';
    }

    buildFontStack(fontFamily: string): string {
        return getFontStack(fontFamily);
    }

    getPlainText(textElement: TextContent | string | null): string {
        if (!textElement) return '';
        if (typeof textElement === 'string') return textElement;
        if ((textElement as { paragraphs?: TextRun[][] }).paragraphs) {
            return (textElement as { paragraphs: TextRun[][] }).paragraphs
                .map(p => p.map(r => r.text).join(''))
                .join(' ');
        }
        return '';
    }

    getTextColor(textElement: TextContent | string | null): string | null {
        if (!textElement || typeof textElement === 'string') return null;
        const paras = (textElement as { paragraphs?: TextRun[][] }).paragraphs;
        if (paras?.[0]?.[0]) return paras[0][0].color ?? null;
        return null;
    }

    truncateText(text: string, maxLength: number): string {
        if (text.length <= maxLength) return text;
        return text.substring(0, maxLength) + '...';
    }

    escapeHtml(text: string): string {
        if (!text) return '';
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }
}
