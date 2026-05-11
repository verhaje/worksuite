import { DocumentPath } from './DocumentPath';
import { IStyleProperties } from './IStyleProperties';

export interface IRunSelectionRange {
  readonly path: readonly number[];
  readonly startOffset: number;
  readonly endOffset: number;
  readonly fullLength: number;
}

export type InlineStyleCommand = 'bold' | 'italic' | 'underline' | 'strikethrough' | 'subscript' | 'superscript';
export type HeaderStyleLevel = 'normal' | 'heading1' | 'heading2' | 'heading3';
export type ParagraphAlignment = 'left' | 'center' | 'right' | 'justify';
export type ParagraphListType = 'none' | 'bullet' | 'decimal';

export interface IUpdateRunTextCommand {
  readonly type: 'updateRunText';
  readonly path: DocumentPath;
  readonly text: string;
}

export interface IToggleInlineStyleCommand {
  readonly type: 'toggleInlineStyle';
  readonly path: DocumentPath;
  readonly style: InlineStyleCommand;
  readonly enabled?: boolean;
}

export interface IInsertParagraphCommand {
  readonly type: 'insertParagraph';
  readonly index: number;
  readonly text?: string;
}

export interface IDeleteParagraphCommand {
  readonly type: 'deleteParagraph';
  readonly index: number;
}

export interface IUpdateTableCellTextCommand {
  readonly type: 'updateTableCellText';
  readonly path: DocumentPath;
  readonly text: string;
}

export interface ISetRunFontFamilyCommand {
  readonly type: 'setRunFontFamily';
  readonly path: DocumentPath;
  readonly fontFamily: string;
}

export interface ISetRunFontSizeCommand {
  readonly type: 'setRunFontSize';
  readonly path: DocumentPath;
  readonly fontSize: string;
}

export interface ISetRunColorCommand {
  readonly type: 'setRunColor';
  readonly path: DocumentPath;
  readonly color: string;
}

export interface ISetRunHighlightColorCommand {
  readonly type: 'setRunHighlightColor';
  readonly path: DocumentPath;
  readonly color: string;
}

export interface ISetParagraphHeaderStyleCommand {
  readonly type: 'setParagraphHeaderStyle';
  readonly index: number;
  readonly level: HeaderStyleLevel;
}

export interface ISetParagraphHeaderStyleRangeCommand {
  readonly type: 'setParagraphHeaderStyleRange';
  readonly indexes: readonly number[];
  readonly level: HeaderStyleLevel;
}

export interface ISetParagraphAlignmentCommand {
  readonly type: 'setParagraphAlignment';
  readonly index: number;
  readonly alignment: ParagraphAlignment;
}

export interface ISetParagraphAlignmentRangeCommand {
  readonly type: 'setParagraphAlignmentRange';
  readonly indexes: readonly number[];
  readonly alignment: ParagraphAlignment;
}

export interface IInsertLineBreakCommand {
  readonly type: 'insertLineBreak';
  readonly path: DocumentPath;
}

export interface IInsertPageBreakCommand {
  readonly type: 'insertPageBreak';
  readonly path: DocumentPath;
}

export interface IInsertColumnBreakCommand {
  readonly type: 'insertColumnBreak';
  readonly path: DocumentPath;
}

export interface IInsertTabCommand {
  readonly type: 'insertTab';
  readonly path: DocumentPath;
}

export interface IInsertImageCommand {
  readonly type: 'insertImage';
  readonly path: DocumentPath;
  readonly dataUrl: string;
  readonly alt?: string;
  readonly widthPx?: number;
  readonly heightPx?: number;
}

export interface IInsertPageNumberCommand {
  readonly type: 'insertPageNumber';
  readonly path: DocumentPath;
  readonly numberType: 'current' | 'total';
}

export interface IInsertTableOfContentsCommand {
  readonly type: 'insertTableOfContents';
  readonly atIndex: number;
}

export interface IInsertCommentCommand {
  readonly type: 'insertComment';
  readonly path: DocumentPath;
  readonly commentText: string;
  readonly author?: string;
}

export interface IMoveImageCommand {
  readonly type: 'moveImage';
  readonly fromPath: DocumentPath;
  readonly toPath: DocumentPath;
}

export interface IMoveChartCommand {
  readonly type: 'moveChart';
  readonly fromPath: DocumentPath;
  readonly toPath: DocumentPath;
}

export interface IResizeImageCommand {
  readonly type: 'resizeImage';
  readonly path: DocumentPath;
  readonly widthPx: number;
  readonly heightPx: number;
}

export interface IUpdateImageSettingsCommand {
  readonly type: 'updateImageSettings';
  readonly path: DocumentPath;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly cropLeft: number;
  readonly cropTop: number;
  readonly cropRight: number;
  readonly cropBottom: number;
  readonly shadow: boolean;
  readonly transparency: number;
  readonly hyperlink: string;
}

export interface IDeleteImageCommand {
  readonly type: 'deleteImage';
  readonly path: DocumentPath;
}

export interface IDeleteShapeCommand {
  readonly type: 'deleteShape';
  readonly path: DocumentPath;
}

export interface IDeleteChartCommand {
  readonly type: 'deleteChart';
  readonly path: DocumentPath;
}

export interface IInsertTableRowCommand {
  readonly type: 'insertTableRow';
  readonly path: DocumentPath;
}

export interface IDeleteTableRowCommand {
  readonly type: 'deleteTableRow';
  readonly path: DocumentPath;
}

export interface IAddHyperlinkCommand {
  readonly type: 'addHyperlink';
  readonly path: DocumentPath;
  readonly href: string;
  readonly text?: string;
}

export interface IUpdateHyperlinkCommand {
  readonly type: 'updateHyperlink';
  readonly path: DocumentPath;
  readonly href: string;
  readonly text?: string;
}

export interface IRemoveHyperlinkCommand {
  readonly type: 'removeHyperlink';
  readonly path: DocumentPath;
}

export interface ISetParagraphListCommand {
  readonly type: 'setParagraphList';
  readonly index: number;
  readonly listType: ParagraphListType;
  readonly level?: number;
}

export interface ISetParagraphListRangeCommand {
  readonly type: 'setParagraphListRange';
  readonly indexes: readonly number[];
  readonly listType: ParagraphListType;
  readonly level?: number;
}

export interface IInsertTableCellCommand {
  readonly type: 'insertTableCell';
  readonly path: DocumentPath;
}

export interface IDeleteTableCellCommand {
  readonly type: 'deleteTableCell';
  readonly path: DocumentPath;
}

export interface IInsertTableCommand {
  readonly type: 'insertTable';
  readonly index: number;
  readonly rows?: number;
  readonly columns?: number;
}

export interface IMergeTableCellsCommand {
  readonly type: 'mergeTableCells';
  readonly tableIndex: number;
  readonly cellPaths: ReadonlyArray<readonly [number, number]>;
}

export interface IMergeTableRowsCommand {
  readonly type: 'mergeTableRows';
  readonly tableIndex: number;
  readonly rowIndexes: readonly number[];
}

export interface IMergeTableColumnsCommand {
  readonly type: 'mergeTableColumns';
  readonly tableIndex: number;
  readonly columnIndexes: readonly number[];
}

export interface IUnmergeTableCellCommand {
  readonly type: 'unmergeTableCell';
  readonly tableIndex: number;
  readonly rowIndex: number;
  readonly cellIndex: number;
}

export interface IInsertTableColumnCommand {
  readonly type: 'insertTableColumn';
  readonly tableIndex: number;
  readonly columnIndex: number;
}

export interface IDeleteTableColumnCommand {
  readonly type: 'deleteTableColumn';
  readonly tableIndex: number;
  readonly columnIndex: number;
}

export interface ISetTableColumnWidthCommand {
  readonly type: 'setTableColumnWidth';
  readonly tableIndex: number;
  readonly columnIndex: number;
  readonly width: string;
}

export interface ISetTableRowHeightCommand {
  readonly type: 'setTableRowHeight';
  readonly tableIndex: number;
  readonly rowIndex: number;
  readonly height: string | null;
  readonly heightRule?: 'auto' | 'atLeast' | 'exact';
}

export interface ISetHeaderFooterTextCommand {
  readonly type: 'setHeaderFooterText';
  readonly target: 'header' | 'footer';
  readonly variant: 'default' | 'first' | 'even';
  readonly text: string;
  readonly sectionIndex?: number;
}

export interface IStyleRunRangeCommand {
  readonly type: 'styleRunRange';
  readonly path: DocumentPath;
  readonly startOffset: number;
  readonly endOffset: number;
  readonly style: Partial<IStyleProperties>;
}

export interface IInsertShapeCommand {
  readonly type: 'insertShape';
  /** Path of the run after which the shape is inserted. */
  readonly path: DocumentPath;
  /** Geometry type key (matches CLIP_PATHS in the slides ShapeRenderer). */
  readonly geometry: string;
  /** Optional width in pixels (defaults to 120). */
  readonly widthPx?: number;
  /** Optional height in pixels (defaults to 80). */
  readonly heightPx?: number;
}

export interface IInsertChartCommand {
  readonly type: 'insertChart';
  /** Path of the run after which the chart is inserted. */
  readonly path: DocumentPath;
  /** User chart payload used by Word chart renderer. */
  readonly userChart: import('@/shared/chart/types').StaticUserChart;
  /** Optional width in pixels (defaults to 500). */
  readonly widthPx?: number;
  /** Optional height in pixels (defaults to 300). */
  readonly heightPx?: number;
}

export interface IRotateImageCommand {
  readonly type: 'rotateImage';
  /** Path to the image element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  /** Absolute rotation in degrees (0–359). Positive = clockwise. */
  readonly degrees: number;
}

export interface IRotateShapeCommand {
  readonly type: 'rotateShape';
  /** Path to the shape element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  /** Absolute rotation in degrees (0–359). Positive = clockwise. */
  readonly degrees: number;
}

export interface IRotateChartCommand {
  readonly type: 'rotateChart';
  /** Path to the chart element (paragraphIndex, childIndex or nested). */
  readonly path: DocumentPath;
  /** Absolute rotation in degrees (0–359). Positive = clockwise. */
  readonly degrees: number;
}

/**
 * Inserts a pre-built element (image, shape, text-box, etc.) into
 * the paragraph identified by `paragraphIndex`, after `afterChildIndex`.
 * Pass afterChildIndex = -1 to prepend.
 */
export interface IInsertElementCommand {
  readonly type: 'insertElement';
  readonly paragraphIndex: number;
  readonly afterChildIndex: number;
  readonly element: import('./IDocumentElement').IDocumentElement;
}

/**
 * Inserts one or more body-level elements (paragraphs, tables, etc.)
 * at `index` in the document body.
 */
export interface IInsertBodyElementsCommand {
  readonly type: 'insertBodyElements';
  readonly index: number;
  readonly elements: readonly import('./IDocumentElement').IDocumentElement[];
}

export interface IInsertCoverPageCommand {
  readonly type: 'insertCoverPage';
  readonly index?: number;
  readonly layout?: 'classic' | 'minimal' | 'sidebar';
  readonly title?: string;
  readonly subtitle?: string;
  readonly author?: string;
  readonly dateText?: string;
}

/**
 * Deletes any body-level element (paragraph or table) at `index`, regardless
 * of its content. Ensures the document always retains at least one paragraph.
 */
export interface IDeleteBodyElementCommand {
  readonly type: 'deleteBodyElement';
  readonly index: number;
}

/**
 * Deletes text across a run/paragraph range and merges the surrounding content.
 * When the start and end paragraphs differ, all paragraphs in between are removed
 * and the remaining head of the start paragraph is joined with the remaining tail
 * of the end paragraph.
 */
export interface IDeleteRangeCommand {
  readonly type: 'deleteRange';
  readonly startParagraphIndex: number;
  readonly startRunIndex: number;
  readonly startCharOffset: number;
  readonly endParagraphIndex: number;
  readonly endRunIndex: number;
  readonly endCharOffset: number;
}

export interface IResizeShapeCommand {
  readonly type: 'resizeShape';
  /** Path to the shape element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly widthPx: number;
  readonly heightPx: number;
}

export interface IResizeChartCommand {
  readonly type: 'resizeChart';
  /** Path to the chart element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly widthPx: number;
  readonly heightPx: number;
}

export interface IUpdateChartCommand {
  readonly type: 'updateChart';
  /** Path to the chart element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly userChart: import('@/shared/chart/types').StaticUserChart;
}

export interface ISetShapeFillColorCommand {
  readonly type: 'setShapeFillColor';
  /** Path to the shape element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly color: string;
}

export interface ISetShapeStrokeColorCommand {
  readonly type: 'setShapeStrokeColor';
  /** Path to the shape element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly color: string;
}

export interface ISetShapeStrokeStyleCommand {
  readonly type: 'setShapeStrokeStyle';
  /** Path to the shape element (paragraphIndex, childIndex). */
  readonly path: DocumentPath;
  readonly style: 'none' | 'solid' | 'dash' | 'dot';
}

export interface ISetTableThemeCommand {
  readonly type: 'setTableTheme';
  /** Index of the table in the document body. */
  readonly tableIndex: number;
  /** CSS class name for the theme (e.g. 'word-table-theme-blue'). Empty string to clear. */
  readonly themeClass: string;
}

/**
 * Splits a paragraph at a run/character boundary.
 * The text before the caret stays in the original paragraph; the text from the
 * caret onward (plus any subsequent runs) is moved into a newly inserted paragraph.
 */
export interface ISplitParagraphCommand {
  readonly type: 'splitParagraph';
  /** Index of the paragraph in the document body. */
  readonly paragraphIndex: number;
  /** Index of the run within the paragraph where the caret sits. */
  readonly runIndex: number;
  /** Character offset within the run at which to split. */
  readonly charOffset: number;
}

export interface ISetTableMarginCommand {
  readonly type: 'setTableMargin';
  readonly tableIndex: number;
  readonly marginLeft?: string | null;
  readonly marginTop?: string | null;
}

export interface ISetSectionColumnsCommand {
  readonly type: 'setSectionColumns';
  readonly paragraphIndex: number;
  readonly columnCount: number;
  readonly columnGapPx?: number;
  readonly columnSeparator?: boolean;
}

export interface IApplyNamedStyleCommand {
  readonly type: 'applyNamedStyle';
  readonly indexes: readonly number[];
  readonly styleId: string;
}

export interface IUpdateNamedStyleCommand {
  readonly type: 'updateNamedStyle';
  readonly styleId: string;
  readonly name?: string;
  readonly paragraphProperties?: Partial<IStyleProperties>;
  readonly runProperties?: Partial<IStyleProperties>;
}

export interface ICreateNamedStyleCommand {
  readonly type: 'createNamedStyle';
  readonly id: string;
  readonly name: string;
  readonly basedOn?: string;
  readonly paragraphProperties?: Partial<IStyleProperties>;
  readonly runProperties?: Partial<IStyleProperties>;
}

export type IEditCommand =
  | IUpdateRunTextCommand
  | IToggleInlineStyleCommand
  | IInsertParagraphCommand
  | IDeleteParagraphCommand
  | IUpdateTableCellTextCommand
  | ISetRunFontFamilyCommand
  | ISetRunFontSizeCommand
  | ISetRunColorCommand
  | ISetRunHighlightColorCommand
  | ISetParagraphHeaderStyleCommand
  | ISetParagraphHeaderStyleRangeCommand
  | ISetParagraphAlignmentCommand
  | ISetParagraphAlignmentRangeCommand
  | IInsertLineBreakCommand
  | IInsertPageBreakCommand
  | IInsertColumnBreakCommand
  | IInsertTabCommand
  | IInsertImageCommand
  | IInsertPageNumberCommand
  | IInsertTableOfContentsCommand
  | IInsertCommentCommand
  | IMoveImageCommand
  | IMoveChartCommand
  | IResizeImageCommand
  | IUpdateImageSettingsCommand
  | IDeleteImageCommand
  | IDeleteShapeCommand
  | IDeleteChartCommand
  | IInsertTableRowCommand
  | IDeleteTableRowCommand
  | IAddHyperlinkCommand
  | IUpdateHyperlinkCommand
  | IRemoveHyperlinkCommand
  | ISetParagraphListCommand
  | ISetParagraphListRangeCommand
  | IInsertTableCellCommand
  | IDeleteTableCellCommand
  | IInsertTableCommand
  | IMergeTableCellsCommand
  | IMergeTableRowsCommand
  | IMergeTableColumnsCommand
  | IUnmergeTableCellCommand
  | IInsertTableColumnCommand
  | IDeleteTableColumnCommand
  | ISetTableColumnWidthCommand
  | ISetTableRowHeightCommand
  | ISetHeaderFooterTextCommand
  | IStyleRunRangeCommand
  | IInsertShapeCommand
  | IInsertChartCommand
  | IRotateImageCommand
  | IRotateShapeCommand
  | IRotateChartCommand
  | IResizeShapeCommand
  | IResizeChartCommand
  | IUpdateChartCommand
  | ISetShapeFillColorCommand
  | ISetShapeStrokeColorCommand
  | ISetShapeStrokeStyleCommand
  | IInsertElementCommand
  | IInsertBodyElementsCommand
  | IInsertCoverPageCommand
  | IDeleteBodyElementCommand
  | IDeleteRangeCommand
  | ISetTableThemeCommand
  | ISplitParagraphCommand
  | ISetTableMarginCommand
  | ISetSectionColumnsCommand
  | IApplyNamedStyleCommand
  | IUpdateNamedStyleCommand
  | ICreateNamedStyleCommand;
