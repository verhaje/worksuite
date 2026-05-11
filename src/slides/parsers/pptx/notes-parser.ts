/**
 * Parses the text content of a PPTX notes slide XML document.
 *
 * A notes slide (`ppt/notesSlides/notesSlideN.xml`) contains two shapes:
 *   - A slide-image placeholder (ph type="sldImg")
 *   - A body text placeholder (ph type="body") — this is what we extract
 *
 * Returns plain text with newlines, or null if no notes content exists.
 */
export class NotesParser {
    parse(notesDoc: Document): string | null {
        const shapes = notesDoc.getElementsByTagName('p:sp');

        for (const sp of Array.from(shapes)) {
            const ph = sp.getElementsByTagName('p:ph')[0];
            if (!ph) continue;
            // The notes body placeholder has type="body" (and idx="1")
            if (ph.getAttribute('type') !== 'body') continue;

            const txBody = sp.getElementsByTagName('p:txBody')[0];
            if (!txBody) return null;

            const paragraphs = txBody.getElementsByTagName('a:p');
            const lines: string[] = [];
            for (const para of Array.from(paragraphs)) {
                const runs = para.getElementsByTagName('a:t');
                let line = '';
                for (const run of Array.from(runs)) {
                    line += run.textContent ?? '';
                }
                lines.push(line);
            }
            const text = lines.join('\n').trim();
            return text || null;
        }
        return null;
    }
}
