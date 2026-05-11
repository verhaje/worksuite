/**
 * Represents the type of a document element.
 * Open for extension — add new element types without modifying existing code.
 */
export enum ElementType {
  Paragraph = 'paragraph',
  Run = 'run',
  Table = 'table',
  TableRow = 'tableRow',
  TableCell = 'tableCell',
  Image = 'image',
  Shape = 'shape',
  Diagram = 'diagram',
  Chart = 'chart',
  Hyperlink = 'hyperlink',
  LineBreak = 'lineBreak',
  PageBreak = 'pageBreak',
  ColumnBreak = 'columnBreak',
  Tab = 'tab',
  PageNumber = 'pageNumber',
  TrackedInsert = 'trackedInsert',
  TrackedDelete = 'trackedDelete',
  CommentRef = 'commentRef',
  FootnoteRef = 'footnoteRef',
  TextBox = 'textBox',
  Math = 'math',
  ShapeGroup = 'shapeGroup',
}
