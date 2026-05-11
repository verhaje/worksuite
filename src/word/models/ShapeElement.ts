import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class ShapeElement extends DocumentElement {
  constructor(
    /** Rich content (ParagraphElements / RunElements) parsed from the shape body. */
    public readonly richText: IDocumentElement[],
    style: IStyleProperties = {},
    public readonly geometry: string = 'rect',
    public readonly hasArrowHead: boolean = false,
    public readonly hasArrowTail: boolean = false,
    public readonly rotation: number = 0,
    public readonly flipH: boolean = false,
    public readonly flipV: boolean = false,
    public readonly arrowHeadType: string | null = null,
    public readonly arrowTailType: string | null = null,
    /** SVG path `d` attribute for custom geometry shapes (a:custGeom). */
    public readonly customPath: string | null = null,
    /** Adjust values from a:avLst (e.g. { adj: 50000 } for triangle apex). */
    public readonly adjustValues: Record<string, number> = {},
  ) {
    super(ElementType.Shape, [], style);
  }
}