import { IDocumentElement } from '../interfaces';
import { PageNumberElement } from '../models';
import { FieldCharMarker, InstrTextMarker } from './RunParser';

/**
 * Single Responsibility: resolves complex field code sequences
 * (FieldCharMarker begin → InstrTextMarker → separate → display runs → end)
 * into concrete model elements.
 *
 * Shared by ParagraphParser and HyperlinkParser so both resolve inline fields.
 */
export class FieldCodeResolver {
  resolve(children: IDocumentElement[]): IDocumentElement[] {
    const result: IDocumentElement[] = [];
    let i = 0;

    while (i < children.length) {
      const child = children[i];

      if (child instanceof FieldCharMarker && child.fieldCharType === 'begin') {
        let instruction = '';
        const displayElements: IDocumentElement[] = [];
        i++;

        // Collect instruction text until 'separate' or 'end'
        while (i < children.length) {
          const current = children[i];
          if (current instanceof InstrTextMarker) {
            instruction += current.instruction;
            i++;
          } else if (current instanceof FieldCharMarker && current.fieldCharType === 'separate') {
            i++;
            break;
          } else if (current instanceof FieldCharMarker && current.fieldCharType === 'end') {
            break;
          } else {
            i++;
          }
        }

        // Capture display runs until 'end'
        while (i < children.length) {
          const current = children[i];
          if (current instanceof FieldCharMarker && current.fieldCharType === 'end') {
            i++;
            break;
          }
          if (!(current instanceof FieldCharMarker) && !(current instanceof InstrTextMarker)) {
            displayElements.push(current);
          }
          i++;
        }

        result.push(...this.resolveInstruction(instruction.trim(), displayElements));
      } else if (child instanceof FieldCharMarker || child instanceof InstrTextMarker) {
        // Orphaned markers — skip
        i++;
      } else {
        result.push(child);
        i++;
      }
    }

    return result;
  }

  private resolveInstruction(instruction: string, displayElements: IDocumentElement[]): IDocumentElement[] {
    if (/\bPAGE\b/i.test(instruction)) {
      return [new PageNumberElement('current')];
    }
    if (/\bNUMPAGES\b|\bSECTIONPAGES\b/i.test(instruction)) {
      return [new PageNumberElement('total')];
    }
    // PAGEREF, TOC, DATE, and other fields — render the pre-computed display text
    return displayElements;
  }
}
