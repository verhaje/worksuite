/**
 * VideoManager handles reading a local video (or audio) File into a data URL
 * and extracting metadata needed to build a VideoShape.
 */

export interface VideoFileResult {
  /** Data URL containing the full video/audio binary. */
  src: string;
  /** MIME type reported by the browser (e.g. "video/mp4"). */
  mimeType: string;
  /** True when the file is an audio-only format. */
  isAudio: boolean;
}

/** MIME type prefixes considered audio-only. */
const AUDIO_MIME_PREFIXES = ['audio/'];

/** Accepted MIME type prefixes for video and audio files. */
const ACCEPTED_MIME_PREFIXES = ['video/', 'audio/'];

export class VideoManager {
  /**
   * Returns true if the given file is a video or audio file this manager can handle.
   */
  static isAccepted(file: File): boolean {
    return ACCEPTED_MIME_PREFIXES.some((prefix) => file.type.startsWith(prefix));
  }

  /**
   * Reads a video or audio File as a data URL and extracts metadata.
   * Rejects when the file is not a supported media type or reading fails.
   */
  readVideoFile(file: File): Promise<VideoFileResult> {
    if (!VideoManager.isAccepted(file)) {
      return Promise.reject(new Error(`Unsupported media type: ${file.type}`));
    }

    const mimeType = file.type;
    const isAudio = AUDIO_MIME_PREFIXES.some((prefix) => mimeType.startsWith(prefix));

    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const src = e.target?.result as string | undefined;
        if (!src) {
          reject(new Error('Failed to read video file'));
          return;
        }
        resolve({ src, mimeType, isAudio });
      };
      reader.onerror = () => reject(new Error('FileReader error while reading video'));
      reader.readAsDataURL(file);
    });
  }
}
