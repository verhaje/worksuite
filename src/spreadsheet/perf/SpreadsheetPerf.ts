export class SpreadsheetPerf {
  private static sequence = 0;
  private static readonly prefix = 'worksuite:spreadsheet:';

  static isSupported(): boolean {
    return typeof performance !== 'undefined'
      && typeof performance.mark === 'function'
      && typeof performance.measure === 'function';
  }

  static begin(name: string): () => void {
    if (!SpreadsheetPerf.isSupported()) return () => {};

    const id = `${SpreadsheetPerf.prefix}${name}:${SpreadsheetPerf.sequence += 1}`;
    const startMark = `${id}:start`;
    const endMark = `${id}:end`;
    performance.mark(startMark);

    return () => {
      performance.mark(endMark);
      try {
        performance.measure(`${SpreadsheetPerf.prefix}${name}`, startMark, endMark);
      } catch {
        // Ignore measure failures in older runtimes.
      }
      performance.clearMarks(startMark);
      performance.clearMarks(endMark);
    };
  }

  static measureSync<T>(name: string, action: () => T): T {
    const end = SpreadsheetPerf.begin(name);
    try {
      return action();
    } finally {
      end();
    }
  }

  static async measure<T>(name: string, action: () => Promise<T> | T): Promise<T> {
    const end = SpreadsheetPerf.begin(name);
    try {
      return await action();
    } finally {
      end();
    }
  }
}