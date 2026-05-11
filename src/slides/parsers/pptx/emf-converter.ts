import { EMFLiteConverter } from './emf-to-svg';
import type { EmfConversionResult } from '../../types';

interface EMFConverterOptions {
    externalUrl?: string;
}

interface ExternalConverter {
    emfToSvg: (input: Blob | ArrayBuffer | Uint8Array, label?: string | null) => Promise<EmfConversionResult>;
}

/**
 * EMF Converter orchestrator.
 * Tries the built-in lite converter first, then an optional external converter,
 * and returns a placeholder when nothing works.
 */
export class EMFConverter {
    private readonly externalUrl: string | undefined;
    private _fullConverterPromise: Promise<ExternalConverter | null> | null = null;

    constructor(options: EMFConverterOptions = {}) {
        this.externalUrl = options.externalUrl;
    }

    async convertToObjectUrl(input: Blob | ArrayBuffer | Uint8Array, label: string | null = null): Promise<string | null> {
        const result = await this.convertToSvg(input, label);
        if (!result || !result.svgText) return null;
        const blob = new Blob([result.svgText], { type: 'image/svg+xml' });
        return URL.createObjectURL(blob);
    }

    async convertToSvg(input: Blob | ArrayBuffer | Uint8Array, label: string | null = null): Promise<EmfConversionResult> {
        // 1) Try the built-in lite converter
        try {
            const res = await EMFLiteConverter.emfToSvg(input, label);
            if (res && res.svgText) return res;
        } catch (e) {
            console.warn('Lite EMF converter failed, trying full converter', e);
        }

        // 2) Try an external/full converter if available
        const full = await this.getFullConverter();
        if (full && typeof full.emfToSvg === 'function') {
            try {
                const res = await full.emfToSvg(input, label);
                if (res && res.svgText) return res;
            } catch (e) {
                console.warn('Full EMF converter failed, will fall back to placeholder', e);
            }
        }

        // 3) Placeholder
        return this.placeholderSvg(label);
    }

    private async getFullConverter(): Promise<ExternalConverter | null> {
        // Check globally exposed converter
        const globalEMF = (globalThis as Record<string, unknown>)['EMFPlusConverter'] as ExternalConverter | undefined;
        if (globalEMF && typeof globalEMF.emfToSvg === 'function') {
            return globalEMF;
        }

        if (this._fullConverterPromise) return this._fullConverterPromise;
        if (!this.externalUrl) return null;

        this._fullConverterPromise = new Promise<ExternalConverter | null>((resolve) => {
            const script = document.createElement('script');
            script.src = this.externalUrl!;
            script.async = true;
            script.onload = () => {
                const g = globalThis as Record<string, unknown>;
                const plusConverter = g['EMFPlusConverter'] as ExternalConverter | undefined;
                if (plusConverter && typeof plusConverter.emfToSvg === 'function') {
                    resolve(plusConverter);
                    return;
                }
                const emf2svg = g['emf2svg'];
                if (emf2svg && typeof (emf2svg as ExternalConverter).emfToSvg === 'function') {
                    resolve(emf2svg as ExternalConverter);
                    return;
                }
                if (typeof emf2svg === 'function') {
                    resolve({ emfToSvg: emf2svg as ExternalConverter['emfToSvg'] });
                    return;
                }
                resolve(null);
            };
            script.onerror = () => resolve(null);
            document.head.appendChild(script);
        });

        return this._fullConverterPromise;
    }

    placeholderSvg(label: string | null = null): EmfConversionResult {
        const safe = (label ?? 'EMF image').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        return {
            width: 400,
            height: 200,
            svgText:
                `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200" viewBox="0 0 400 200" role="img" aria-label="${safe} unsupported">` +
                `<rect width="400" height="200" fill="#f3f4f6" stroke="#d1d5db"/>` +
                `<text x="200" y="80" text-anchor="middle" font-family="Arial, sans-serif" font-size="18" fill="#4b5563">EMF not rendered</text>` +
                `<text x="200" y="120" text-anchor="middle" font-family="Arial, sans-serif" font-size="14" fill="#6b7280">Unsupported content</text>` +
                `</svg>`
        };
    }
}
