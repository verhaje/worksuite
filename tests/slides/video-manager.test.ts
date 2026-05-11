import { describe, it, expect, vi, beforeEach } from 'vitest';
import { VideoManager } from '@/slides/edit/VideoManager';

// ── helpers ────────────────────────────────────────────────────────────────

function makeFile(name: string, type: string, contents = 'fake-data'): File {
  return new File([contents], name, { type });
}

/**
 * Stub FileReader so tests don't need real browser APIs.
 * Calls onload with the provided result, or onerror when result is null.
 */
function stubFileReader(result: string | null): void {
  const MockFileReader = vi.fn().mockImplementation(() => ({
    readAsDataURL(this: any) {
      if (result !== null) {
        this.onload?.({ target: { result } });
      } else {
        this.onerror?.();
      }
    },
    onload: null as ((e: { target: { result: string | null } }) => void) | null,
    onerror: null as (() => void) | null,
  }));
  vi.stubGlobal('FileReader', MockFileReader);
}

// ── tests ──────────────────────────────────────────────────────────────────

describe('VideoManager', () => {
  const manager = new VideoManager();

  beforeEach(() => {
    vi.unstubAllGlobals();
  });

  describe('isAccepted', () => {
    it('accepts video/mp4', () => {
      expect(VideoManager.isAccepted(makeFile('v.mp4', 'video/mp4'))).toBe(true);
    });

    it('accepts video/webm', () => {
      expect(VideoManager.isAccepted(makeFile('v.webm', 'video/webm'))).toBe(true);
    });

    it('accepts audio/mpeg', () => {
      expect(VideoManager.isAccepted(makeFile('a.mp3', 'audio/mpeg'))).toBe(true);
    });

    it('accepts audio/wav', () => {
      expect(VideoManager.isAccepted(makeFile('a.wav', 'audio/wav'))).toBe(true);
    });

    it('rejects image/png', () => {
      expect(VideoManager.isAccepted(makeFile('i.png', 'image/png'))).toBe(false);
    });

    it('rejects application/pdf', () => {
      expect(VideoManager.isAccepted(makeFile('doc.pdf', 'application/pdf'))).toBe(false);
    });

    it('rejects empty type', () => {
      expect(VideoManager.isAccepted(makeFile('file', ''))).toBe(false);
    });
  });

  describe('readVideoFile', () => {
    it('resolves with src, mimeType and isAudio=false for a video file', async () => {
      const dataUrl = 'data:video/mp4;base64,AAAA';
      stubFileReader(dataUrl);

      const result = await manager.readVideoFile(makeFile('clip.mp4', 'video/mp4'));

      expect(result.src).toBe(dataUrl);
      expect(result.mimeType).toBe('video/mp4');
      expect(result.isAudio).toBe(false);
    });

    it('resolves with isAudio=true for an audio file', async () => {
      const dataUrl = 'data:audio/mpeg;base64,BBBB';
      stubFileReader(dataUrl);

      const result = await manager.readVideoFile(makeFile('song.mp3', 'audio/mpeg'));

      expect(result.isAudio).toBe(true);
    });

    it('rejects for an unsupported file type', async () => {
      await expect(
        manager.readVideoFile(makeFile('img.png', 'image/png')),
      ).rejects.toThrow('Unsupported media type');
    });

    it('rejects when FileReader returns an empty result', async () => {
      const MockFileReader = vi.fn().mockImplementation(() => ({
        readAsDataURL(this: any) {
          this.onload?.({ target: { result: '' } });
        },
        onload: null as ((e: { target: { result: string } }) => void) | null,
        onerror: null,
      }));
      vi.stubGlobal('FileReader', MockFileReader);

      await expect(
        manager.readVideoFile(makeFile('clip.mp4', 'video/mp4')),
      ).rejects.toThrow('Failed to read video file');
    });

    it('rejects when FileReader fires onerror', async () => {
      const MockFileReader = vi.fn().mockImplementation(() => ({
        readAsDataURL(this: any) { this.onerror?.(); },
        onload: null,
        onerror: null as (() => void) | null,
      }));
      vi.stubGlobal('FileReader', MockFileReader);

      await expect(
        manager.readVideoFile(makeFile('clip.mp4', 'video/mp4')),
      ).rejects.toThrow('FileReader error');
    });
  });
});
