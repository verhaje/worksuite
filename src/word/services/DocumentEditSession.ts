import {
  ElementType,
  HeaderStyleLevel,
  IDocumentEditSession,
  IDocumentElement,
  IDocumentLayout,
  IDocumentModel,
  IEditCommand,
  IEditHistory,
  IEditHistoryEntry,
  ParagraphAlignment,
  ParagraphListType,
  IStyleProperties,
} from '../interfaces';
import {
  DocumentModel,
  ColumnBreakElement,
  HyperlinkElement,
  ImageElement,
  LineBreakElement,
  PageBreakElement,
  PageNumberElement,
  ParagraphElement,
  RunElement,
  ShapeElement,
  TabElement,
  TableCellElement,
  TableElement,
  TableRowElement,
  ChartElement,
  CommentRefElement,
} from '../models';
import type { IHeaderFooterSet, IDocumentSection } from '../interfaces';
import { TocGenerator } from '../app/TocGenerator';

/**
 * Maintains an editable in-memory document state and command history.
 */
export class DocumentEditSession implements IDocumentEditSession {
  private static readonly DEFAULT_TABLE_CELL_BORDER = '1px solid #000000';

  private currentModel: IDocumentModel;
  private readonly initialModel: IDocumentModel;
  private readonly sourceFile: File | null;
  private readonly undoStack: IDocumentModel[] = [];
  private readonly redoStack: IDocumentModel[] = [];
  private readonly entries: IEditHistoryEntry[] = [];
  private readonly appliedEntries: IEditHistoryEntry[] = [];
  private readonly undoneEntries: IEditHistoryEntry[] = [];

  constructor(model: IDocumentModel, sourceFile: File | null = null) {
    this.currentModel = model;
    this.initialModel = model;
    this.sourceFile = sourceFile;
  }

  getModel(): IDocumentModel {
    return this.currentModel;
  }

  execute(command: IEditCommand): IDocumentModel {
    const nextModel = this.applyCommand(this.currentModel, command);
    if (nextModel === this.currentModel) {
      return this.currentModel;
    }

    const entry: IEditHistoryEntry = { command, timestamp: Date.now() };
    this.undoStack.push(this.currentModel);
    this.currentModel = nextModel;
    this.redoStack.length = 0;
    this.entries.push(entry);
    this.appliedEntries.push(entry);
    this.undoneEntries.length = 0;
    return this.currentModel;
  }

  /**
   * Apply multiple commands as a single atomic undo entry.
   * All commands are applied against the model in sequence, but only
   * one snapshot is pushed to the undo stack so Ctrl+Z undoes all of them.
   */
  executeBatch(commands: readonly IEditCommand[]): IDocumentModel {
    if (commands.length === 0) return this.currentModel;

    const snapshotBefore = this.currentModel;
    let changed = false;

    for (const command of commands) {
      const nextModel = this.applyCommand(this.currentModel, command);
      if (nextModel !== this.currentModel) {
        this.currentModel = nextModel;
        changed = true;
      }
    }

    if (!changed) return this.currentModel;

    this.undoStack.push(snapshotBefore);
    this.redoStack.length = 0;
    this.undoneEntries.length = 0;
    return this.currentModel;
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  undo(): IDocumentModel {
    if (!this.canUndo()) {
      return this.currentModel;
    }

    const previous = this.undoStack.pop();
    if (!previous) {
      return this.currentModel;
    }

    this.redoStack.push(this.currentModel);
    this.currentModel = previous;

    const undoneEntry = this.appliedEntries.pop();
    if (undoneEntry) {
      this.undoneEntries.push(undoneEntry);
    }

    return this.currentModel;
  }

  redo(): IDocumentModel {
    if (!this.canRedo()) {
      return this.currentModel;
    }

    const next = this.redoStack.pop();
    if (!next) {
      return this.currentModel;
    }

    this.undoStack.push(this.currentModel);
    this.currentModel = next;

    const reappliedEntry = this.undoneEntries.pop();
    if (reappliedEntry) {
      this.appliedEntries.push(reappliedEntry);
    }

    return this.currentModel;
  }

  isDirty(): boolean {
    return this.currentModel !== this.initialModel;
  }

  getHistory(): IEditHistory {
    return {
      undoStackSize: this.undoStack.length,
      redoStackSize: this.redoStack.length,
      entries: [...this.entries],
    };
  }

  getAppliedHistory(): readonly IEditHistoryEntry[] {
    return [...this.appliedEntries];
  }

  getSourceFile(): File | null {
    return this.sourceFile;
  }

  private applyCommand(model: IDocumentModel, command: IEditCommand): IDocumentModel {
    switch (command.type) {
      case 'updateRunText':
        return this.updateRunText(model, command.path, command.text);
      case 'toggleInlineStyle':
        return this.toggleInlineStyle(model, command.path, command.style, command.enabled);
      case 'insertParagraph':
        return this.insertParagraph(model, command.index, command.text ?? '');
      case 'deleteParagraph':
        return this.deleteParagraph(model, command.index);
      case 'updateTableCellText':
        return this.updateTableCellText(model, command.path, command.text);
      case 'setRunFontFamily':
        return this.setRunStyleValue(model, command.path, 'fontFamily', command.fontFamily);
      case 'setRunFontSize':
        return this.setRunStyleValue(model, command.path, 'fontSize', command.fontSize);
      case 'setRunColor':
        return this.setRunStyleValue(model, command.path, 'color', command.color);
      case 'setRunHighlightColor':
        return this.setRunStyleValue(model, command.path, 'backgroundColor', command.color);
      case 'styleRunRange':
        return this.styleRunRange(model, command.path, command.startOffset, command.endOffset, command.style);
      case 'setParagraphHeaderStyle':
        return this.setParagraphHeaderStyle(model, command.index, command.level);
      case 'setParagraphHeaderStyleRange':
        return this.applyOnParagraphIndexes(model, command.indexes, (nextModel, index) =>
          this.setParagraphHeaderStyle(nextModel, index, command.level));
      case 'setParagraphAlignment':
        return this.setParagraphAlignment(model, command.index, command.alignment);
      case 'setParagraphAlignmentRange':
        return this.applyOnParagraphIndexes(model, command.indexes, (nextModel, index) =>
          this.setParagraphAlignment(nextModel, index, command.alignment));
      case 'insertLineBreak':
        return this.insertInlineElementAfterRun(model, command.path, new LineBreakElement());
      case 'insertPageBreak':
        return this.insertInlineElementAfterRun(model, command.path, new PageBreakElement());
      case 'insertColumnBreak':
        return this.insertInlineElementAfterRun(model, command.path, new ColumnBreakElement());
      case 'insertTab':
        return this.insertInlineElementAfterRun(model, command.path, new TabElement());
      case 'insertImage':
        return this.insertInlineElementAfterRun(
          model,
          command.path,
          new ImageElement(
            command.dataUrl,
            command.alt ?? 'Inserted image',
            {
              ...(typeof command.widthPx === 'number' && command.widthPx > 0 ? { width: `${Math.round(command.widthPx)}px` } : {}),
              ...(typeof command.heightPx === 'number' && command.heightPx > 0 ? { height: `${Math.round(command.heightPx)}px` } : {}),
            },
          ),
        );
      case 'insertPageNumber':
        return this.insertInlineElementAfterRun(
          model,
          command.path,
          new PageNumberElement(command.numberType),
        );
      case 'insertShape':
        return this.insertInlineElementAfterRun(
          model,
          command.path,
          new ShapeElement([], {
            width: `${command.widthPx ?? 120}px`,
            height: `${command.heightPx ?? 80}px`,
            backgroundColor: '#3b82f6',
            borderTop: '2px solid #1e40af',
            borderRight: '2px solid #1e40af',
            borderBottom: '2px solid #1e40af',
            borderLeft: '2px solid #1e40af',
          }, command.geometry),
        );
      case 'insertChart':
        return this.insertInlineElementAfterRun(
          model,
          command.path,
          new ChartElement(
            null,
            {
              width: `${command.widthPx ?? 500}px`,
              height: `${command.heightPx ?? 300}px`,
            },
            command.userChart,
            0,
          ),
        );
      case 'moveImage':
        return this.moveImage(model, command.fromPath, command.toPath);
      case 'moveChart':
        return this.moveChart(model, command.fromPath, command.toPath);
      case 'resizeImage':
        return this.resizeImage(model, command.path, command.widthPx, command.heightPx);
      case 'deleteImage':
        return this.deleteImage(model, command.path);
      case 'deleteShape':
        return this.deleteShape(model, command.path);
      case 'deleteChart':
        return this.deleteChart(model, command.path);
      case 'insertTableRow':
        return this.insertTableRow(model, command.path);
      case 'deleteTableRow':
        return this.deleteTableRow(model, command.path);
      case 'addHyperlink':
        return this.addHyperlink(model, command.path, command.href, command.text);
      case 'updateHyperlink':
        return this.updateHyperlink(model, command.path, command.href, command.text);
      case 'removeHyperlink':
        return this.removeHyperlink(model, command.path);
      case 'setParagraphList':
        return this.setParagraphList(model, command.index, command.listType, command.level ?? 0);
      case 'setParagraphListRange':
        return this.applyOnParagraphIndexes(model, command.indexes, (nextModel, index) =>
          this.setParagraphList(nextModel, index, command.listType, command.level ?? 0));
      case 'insertTableCell':
        return this.insertTableCell(model, command.path);
      case 'deleteTableCell':
        return this.deleteTableCell(model, command.path);
      case 'insertTable':
        return this.insertTable(model, command.index, command.rows ?? 3, command.columns ?? 3);
      case 'insertTableOfContents':
        return this.insertTableOfContents(model, command.atIndex);
      case 'insertComment':
        return this.insertComment(model, command.path, command.commentText, command.author);
      case 'mergeTableCells':
        return this.mergeTableCells(model, command.tableIndex, command.cellPaths);
      case 'unmergeTableCell':
        return this.unmergeTableCell(model, command.tableIndex, command.rowIndex, command.cellIndex);
      case 'mergeTableRows':
        return this.mergeTableRows(model, command.tableIndex, command.rowIndexes);
      case 'mergeTableColumns':
        return this.mergeTableColumns(model, command.tableIndex, command.columnIndexes);
      case 'insertTableColumn':
        return this.insertTableColumn(model, command.tableIndex, command.columnIndex);
      case 'deleteTableColumn':
        return this.deleteTableColumn(model, command.tableIndex, command.columnIndex);
      case 'setTableColumnWidth':
        return this.setTableColumnWidth(model, command.tableIndex, command.columnIndex, command.width);
      case 'setTableRowHeight':
        return this.setTableRowHeight(model, command.tableIndex, command.rowIndex, command.height, command.heightRule);
      case 'setHeaderFooterText':
        return this.setHeaderFooterText(model, command.target, command.variant, command.text, command.sectionIndex);
      case 'rotateImage':
        return this.rotateImage(model, command.path, command.degrees);
      case 'rotateShape':
        return this.rotateShape(model, command.path, command.degrees);
      case 'rotateChart':
        return this.rotateChart(model, command.path, command.degrees);
      case 'resizeShape':
        return this.resizeShape(model, command.path, command.widthPx, command.heightPx);
      case 'resizeChart':
        return this.resizeChart(model, command.path, command.widthPx, command.heightPx);
      case 'updateChart':
        return this.updateChartData(model, command.path, command.userChart);
      case 'setShapeFillColor':
        return this.setShapeFillColor(model, command.path, command.color);
      case 'setShapeStrokeColor':
        return this.setShapeStrokeColor(model, command.path, command.color);
      case 'setShapeStrokeStyle':
        return this.setShapeStrokeStyle(model, command.path, command.style);
      case 'insertElement':
        return this.insertElementInParagraph(
          model,
          command.paragraphIndex,
          command.afterChildIndex,
          command.element,
        );
      case 'insertBodyElements':
        return this.insertBodyElements(model, command.index, command.elements);
      case 'insertCoverPage':
        return this.insertCoverPage(
          model,
          command.index ?? 0,
          command.layout,
          command.title,
          command.subtitle,
          command.author,
          command.dateText,
        );
      case 'deleteBodyElement':
        return this.deleteBodyElement(model, command.index);
      case 'deleteRange':
        return this.deleteRange(
          model,
          command.startParagraphIndex,
          command.startRunIndex,
          command.startCharOffset,
          command.endParagraphIndex,
          command.endRunIndex,
          command.endCharOffset,
        );
      case 'setTableTheme':
        return this.setTableTheme(model, command.tableIndex, command.themeClass);
      case 'setTableMargin':
        return this.setTableMargin(model, command.tableIndex, command.marginLeft, command.marginTop);
      case 'splitParagraph':
        return this.splitParagraph(
          model,
          command.paragraphIndex,
          command.runIndex,
          command.charOffset,
        );
      case 'setSectionColumns':
        return this.setSectionColumns(
          model,
          command.paragraphIndex,
          command.columnCount,
          command.columnGapPx,
          command.columnSeparator,
        );
      case 'applyNamedStyle':
        return this.applyNamedStyle(model, command.indexes, command.styleId);
      case 'updateNamedStyle':
        return this.updateNamedStyle(model, command.styleId, command.name, command.paragraphProperties, command.runProperties);
      case 'createNamedStyle':
        return this.createNamedStyle(model, command.id, command.name, command.basedOn, command.paragraphProperties, command.runProperties);
      default:
        return model;
    }
  }

  private setTableTheme(model: IDocumentModel, tableIndex: number, themeClass: string): IDocumentModel {
    const tableCandidate = model.body[tableIndex];
    if (!tableCandidate || tableCandidate.type !== ElementType.Table) {
      throw new Error('setTableTheme: table index out of range or not a table.');
    }
    const table = tableCandidate as TableElement;
    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(
      [...table.children],
      { ...table.style },
      [...table.columnWidths],
      table.tableStyleId,
      themeClass || undefined,
    );
    return { ...model, body: nextBody };
  }

  private setTableMargin(
    model: IDocumentModel,
    tableIndex: number,
    marginLeft: string | null | undefined,
    marginTop: string | null | undefined,
  ): IDocumentModel {
    const tableCandidate = model.body[tableIndex];
    if (!tableCandidate || tableCandidate.type !== ElementType.Table) {
      throw new Error('setTableMargin: table index out of range or not a table.');
    }
    const table = tableCandidate as TableElement;
    const nextStyle = { ...table.style };
    if (marginLeft !== undefined) {
      if (marginLeft === null) {
        delete nextStyle.marginLeft;
      } else {
        nextStyle.marginLeft = marginLeft;
      }
    }
    if (marginTop !== undefined) {
      if (marginTop === null) {
        delete nextStyle.marginTop;
      } else {
        nextStyle.marginTop = marginTop;
      }
    }
    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(
      [...table.children],
      nextStyle,
      [...table.columnWidths],
      table.tableStyleId,
      table.cssThemeClass,
    );
    return { ...model, body: nextBody };
  }

  private insertTable(model: IDocumentModel, index: number, rows: number, columns: number): IDocumentModel {
    if (index < 0 || index > model.body.length) {
      throw new Error(`insertTable index out of range: ${index}`);
    }

    const normalizedRows = Math.max(1, Math.floor(rows));
    const normalizedColumns = Math.max(1, Math.floor(columns));
    const defaultColumnWidth = '120pt';
    const defaultRowHeight = '18pt';
    const tableRows: TableRowElement[] = [];

    for (let rowIndex = 0; rowIndex < normalizedRows; rowIndex++) {
      const cells: TableCellElement[] = [];
      for (let colIndex = 0; colIndex < normalizedColumns; colIndex++) {
        cells.push(new TableCellElement(
          [new ParagraphElement([new RunElement('')])],
          this.normalizeTableCellStyle({ width: defaultColumnWidth }),
        ));
      }

      tableRows.push(new TableRowElement(cells, { height: defaultRowHeight }));
    }

    const tableWidth = `${normalizedColumns * Number.parseInt(defaultColumnWidth, 10)}pt`;
    const nextBody = [...model.body];
    nextBody.splice(
      index,
      0,
      new TableElement(
        tableRows,
        { width: tableWidth },
        Array.from({ length: normalizedColumns }, () => defaultColumnWidth),
      ),
    );
    return this.createModelWithBody(model, nextBody);
  }

  private insertTableOfContents(model: IDocumentModel, atIndex: number): IDocumentModel {
    const entries = TocGenerator.scanHeadings(model);
    const tocParagraphs = TocGenerator.generateTocParagraphs(entries);
    
    const clampedIndex = Math.max(0, Math.min(model.body.length, atIndex));
    const nextBody = [...model.body];
    nextBody.splice(clampedIndex, 0, ...tocParagraphs);
    
    return this.createModelWithBody(model, nextBody);
  }

  private insertComment(model: IDocumentModel, path: readonly number[], commentText: string, author?: string): IDocumentModel {
    // Generate a unique comment ID
    const commentId = `comment_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`;
    const commentIndex = (model.comments?.size ?? 0) + 1;
    
    // Create comment content (simple paragraph with the comment text)
    const commentContent = [
      new ParagraphElement([
        new RunElement(commentText),
      ]),
    ];
    
    // Create comment reference element
    const commentRef = new CommentRefElement(
      commentId,
      commentIndex,
      commentContent,
      author || 'User',
      new Date().toISOString(),
    );
    
    // Insert the comment reference at the specified path
    const nextModel = this.insertInlineElementAfterRun(model, path, commentRef);
    
    // Add to comments map
    const nextComments = new Map(model.comments || new Map());
    nextComments.set(commentId, commentContent);
    
    return new DocumentModel(
      nextModel.body,
      nextModel.headers,
      nextModel.footers,
      nextModel.hasFirstPageHeaderFooter,
      nextModel.hasEvenOddHeaderFooter,
      nextModel.layout,
      nextModel.sections,
      nextComments,
      nextModel.footnotes,
      nextModel.endnotes,
      nextModel.themeColorMap,
      nextModel.themeFontMap,
      nextModel.coverPageRanges,
      nextModel.attachedTemplate,
      nextModel.themeFormatScheme,
      nextModel.namedStyles,
      nextModel.isProtected ?? false,
    );
  }

  private updateRunText(model: IDocumentModel, path: readonly number[], text: string): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Run) {
        throw new Error('updateRunText target must be a run element.');
      }

      const run = element as RunElement;
      if (run.text === text) {
        return run;
      }

      return new RunElement(text, { ...run.style });
    });

    return this.createModelWithBody(model, nextBody);
  }

  private toggleInlineStyle(
    model: IDocumentModel,
    path: readonly number[],
    styleCommand: InlineStyleCommand,
    enabled?: boolean,
  ): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Run) {
        throw new Error('toggleInlineStyle target must be a run element.');
      }

      const run = element as RunElement;
      const nextStyle = this.getToggledStyle(run.style, styleCommand, enabled);
      if (this.areStylesEqual(run.style, nextStyle)) {
        return run;
      }

      return new RunElement(run.text, nextStyle);
    });

    return this.createModelWithBody(model, nextBody);
  }

  private insertParagraph(model: IDocumentModel, index: number, text: string): IDocumentModel {
    if (index < 0 || index > model.body.length) {
      throw new Error(`insertParagraph index out of range: ${index}`);
    }

    const paragraphChildren = [new RunElement(text)];
    const paragraph = new ParagraphElement(paragraphChildren);
    const nextBody = [...model.body];
    nextBody.splice(index, 0, paragraph);
    return this.createModelWithBody(model, nextBody);
  }

  private splitParagraph(
    model: IDocumentModel,
    paragraphIndex: number,
    runIndex: number,
    charOffset: number,
  ): IDocumentModel {
    const bodyEl = model.body[paragraphIndex];
    if (!bodyEl || bodyEl.type !== ElementType.Paragraph) {
      return model;
    }

    const para = bodyEl as ParagraphElement;
    const children = para.children;
    const clampedRunIndex = Math.max(0, Math.min(runIndex, children.length - 1));

    // ── Build "before" children (stay in the current paragraph) ──────────────
    const beforeChildren: IDocumentElement[] = [];
    for (let i = 0; i < clampedRunIndex; i++) {
      beforeChildren.push(children[i]);
    }
    const splitChild = children[clampedRunIndex];
    if (splitChild?.type === ElementType.Run) {
      const run = splitChild as RunElement;
      beforeChildren.push(new RunElement(run.text.slice(0, charOffset), { ...run.style }));
    } else if (splitChild) {
      // Non-run inline element: keep it in the before paragraph
      beforeChildren.push(splitChild);
    }
    if (beforeChildren.length === 0) {
      beforeChildren.push(new RunElement(''));
    }

    // ── Build "after" children (move into the new paragraph) ─────────────────
    const afterChildren: IDocumentElement[] = [];
    if (splitChild?.type === ElementType.Run) {
      const run = splitChild as RunElement;
      const textAfter = run.text.slice(charOffset);
      if (textAfter.length > 0) {
        afterChildren.push(new RunElement(textAfter, { ...run.style }));
      }
    }
    for (let i = clampedRunIndex + 1; i < children.length; i++) {
      afterChildren.push(children[i]);
    }
    if (afterChildren.length === 0) {
      afterChildren.push(new RunElement(''));
    }

    const beforeParagraph = new ParagraphElement(
      beforeChildren,
      { ...para.style },
      para.numberingId,
      para.numberingLevel,
      para.numberingFormat,
      para.numberingText,
      para.numberingStart,
    );
    const afterParagraph = new ParagraphElement(
      afterChildren,
      { ...para.style },
      para.numberingId,
      para.numberingLevel,
      para.numberingFormat,
      para.numberingText,
      para.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[paragraphIndex] = beforeParagraph;
    nextBody.splice(paragraphIndex + 1, 0, afterParagraph);
    return this.createModelWithBody(model, nextBody);
  }

  private deleteParagraph(model: IDocumentModel, index: number): IDocumentModel {
    if (index < 0 || index >= model.body.length) {
      throw new Error(`deleteParagraph index out of range: ${index}`);
    }

    const candidate = model.body[index];
    if (candidate.type !== ElementType.Paragraph) {
      throw new Error(`deleteParagraph target at body index ${index} is not a paragraph.`);
    }

    const nextBody = [...model.body];
    nextBody.splice(index, 1);
    return this.createModelWithBody(model, nextBody);
  }

  private updateTableCellText(model: IDocumentModel, path: readonly number[], text: string): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.TableCell) {
        throw new Error('updateTableCellText target must be a table cell element.');
      }

      const cell = element as TableCellElement;
      const paragraph = new ParagraphElement([new RunElement(text)]);
      return new TableCellElement([paragraph], { ...cell.style }, cell.colSpan, cell.rowSpan, cell.verticalMerge);
    });

    return this.createModelWithBody(model, nextBody);
  }

  private setRunStyleValue(
    model: IDocumentModel,
    path: readonly number[],
    key: keyof Pick<IStyleProperties, 'fontFamily' | 'fontSize' | 'color' | 'backgroundColor'>,
    value: string,
  ): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Run) {
        throw new Error(`${key} can only be applied to run elements.`);
      }

      const run = element as RunElement;
      const nextStyle: IStyleProperties = { ...run.style, [key]: value };
      if (this.areStylesEqual(run.style, nextStyle)) {
        return run;
      }

      return new RunElement(run.text, nextStyle);
    });

    return this.createModelWithBody(model, nextBody);
  }

  private styleRunRange(
    model: IDocumentModel,
    path: readonly number[],
    startOffset: number,
    endOffset: number,
    style: Partial<IStyleProperties>,
  ): IDocumentModel {
    if (path.length < 2) {
      throw new Error('styleRunRange path must include at least paragraph and run indexes.');
    }

    // Resolve the paragraph and run using the generic path walker so that
    // both body-level (path.length === 2) and table-cell (path.length === 5) runs work.
    const runPath = path;
    const paragraphPath = path.slice(0, path.length - 1);
    const runIndex = path[path.length - 1];

    const paragraphElement = this.resolveElementAtPath(model, paragraphPath);
    if (!paragraphElement || paragraphElement.type !== ElementType.Paragraph) {
      throw new Error('styleRunRange: resolved parent element is not a paragraph.');
    }
    const paragraph = paragraphElement as ParagraphElement;

    const target = paragraph.children[runIndex];
    if (!target || target.type !== ElementType.Run) {
      throw new Error('styleRunRange target must be a run element.');
    }

    const run = target as RunElement;
    const text = run.text;
    const clampedStart = Math.max(0, Math.min(startOffset, text.length));
    const clampedEnd = Math.max(clampedStart, Math.min(endOffset, text.length));

    let nextChildren: IDocumentElement[];

    if (clampedStart === 0 && clampedEnd === text.length) {
      const nextStyle: IStyleProperties = { ...run.style, ...style };
      if (this.areStylesEqual(run.style, nextStyle)) {
        return model;
      }

      nextChildren = [...paragraph.children];
      nextChildren[runIndex] = new RunElement(text, nextStyle);
    } else {
      const segments: RunElement[] = [];
      if (clampedStart > 0) {
        segments.push(new RunElement(text.slice(0, clampedStart), { ...run.style }));
      }

      segments.push(new RunElement(text.slice(clampedStart, clampedEnd), { ...run.style, ...style }));

      if (clampedEnd < text.length) {
        segments.push(new RunElement(text.slice(clampedEnd), { ...run.style }));
      }

      nextChildren = [...paragraph.children];
      nextChildren.splice(runIndex, 1, ...segments);
    }

    // For body-level paragraphs (2-element path), use the fast replaceParagraph path.
    if (paragraphPath.length === 1) {
      const paragraphIndex = paragraphPath[0];
      return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
    }

    // For nested paragraphs (e.g. inside table cells), rebuild via updateElementAtPath.
    const nextBody = this.updateElementAtPath(model.body, paragraphPath, () => {
      return new ParagraphElement(
        nextChildren,
        { ...paragraph.style },
        paragraph.numberingId,
        paragraph.numberingLevel,
        paragraph.numberingFormat,
        paragraph.numberingText,
        paragraph.numberingStart,
      );
    });
    return this.createModelWithBody(model, nextBody);
  }

  private resolveElementAtPath(model: IDocumentModel, path: readonly number[]): IDocumentElement | null {
    if (path.length === 0) return null;
    let cursor: IDocumentElement | undefined = model.body[path[0]];
    for (let i = 1; i < path.length; i++) {
      if (!cursor) return null;
      const idx = path[i];
      if (idx < 0 || idx >= cursor.children.length) return null;
      cursor = cursor.children[idx];
    }
    return cursor ?? null;
  }

  private setParagraphHeaderStyle(model: IDocumentModel, index: number, level: HeaderStyleLevel): IDocumentModel {
    if (index < 0 || index >= model.body.length) {
      throw new Error(`setParagraphHeaderStyle index out of range: ${index}`);
    }

    const target = model.body[index];
    if (target.type !== ElementType.Paragraph) {
      throw new Error('setParagraphHeaderStyle target must be a paragraph element.');
    }

    const paragraph = target as ParagraphElement;
    const nextParagraphStyle = this.getParagraphStyleForHeaderLevel(paragraph.style, level);
    const nextChildren = paragraph.children.map((child) => this.applyHeaderLevelToChildRuns(child, level));
    const nextParagraph = new ParagraphElement(
      nextChildren,
      nextParagraphStyle,
      paragraph.numberingId,
      paragraph.numberingLevel,
      paragraph.numberingFormat,
      paragraph.numberingText,
      paragraph.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[index] = nextParagraph;
    return this.createModelWithBody(model, nextBody);
  }

  private setParagraphAlignment(
    model: IDocumentModel,
    index: number,
    alignment: ParagraphAlignment,
  ): IDocumentModel {
    if (index < 0 || index >= model.body.length) {
      throw new Error(`setParagraphAlignment index out of range: ${index}`);
    }

    const target = model.body[index];
    if (target.type !== ElementType.Paragraph) {
      throw new Error('setParagraphAlignment target must be a paragraph element.');
    }

    const paragraph = target as ParagraphElement;
    if (paragraph.style.textAlign === alignment) {
      return model;
    }

    const nextParagraph = new ParagraphElement(
      paragraph.children,
      { ...paragraph.style, textAlign: alignment },
      paragraph.numberingId,
      paragraph.numberingLevel,
      paragraph.numberingFormat,
      paragraph.numberingText,
      paragraph.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[index] = nextParagraph;
    return this.createModelWithBody(model, nextBody);
  }

  private insertInlineElementAfterRun(
    model: IDocumentModel,
    path: readonly number[],
    inlineElement: IDocumentElement,
  ): IDocumentModel {
    if (path.length < 2) {
      throw new Error('insert inline command requires a run path.');
    }

    // 5-element path: [tableIndex, rowIndex, cellIndex, paragraphIndex, runIndex]
    if (path.length === 5) {
      const [tableIndex, rowIndex, cellIndex, paragraphIndex, runIndex] = path;

      const tableCandidate = model.body[tableIndex];
      if (!tableCandidate || tableCandidate.type !== ElementType.Table) {
        throw new Error('insert inline command: table index out of range or not a table.');
      }
      const table = tableCandidate as TableElement;

      const rowCandidate = table.children[rowIndex];
      if (!rowCandidate || rowCandidate.type !== ElementType.TableRow) {
        throw new Error('insert inline command: row index out of range or not a table row.');
      }
      const row = rowCandidate as TableRowElement;

      const cellCandidate = row.children[cellIndex];
      if (!cellCandidate || cellCandidate.type !== ElementType.TableCell) {
        throw new Error('insert inline command: cell index out of range or not a table cell.');
      }
      const cell = cellCandidate as TableCellElement;

      const paraCandidate = cell.children[paragraphIndex];
      if (!paraCandidate || paraCandidate.type !== ElementType.Paragraph) {
        throw new Error('insert inline command: paragraph index out of range or not a paragraph.');
      }
      const paragraph = paraCandidate as ParagraphElement;

      if (runIndex < 0 || runIndex >= paragraph.children.length) {
        throw new Error(`insert inline command run index out of range: ${runIndex}`);
      }
      const selectedChild = paragraph.children[runIndex];
      if (selectedChild.type !== ElementType.Run) {
        throw new Error('insert inline command target must be a run element.');
      }

      const nextParaChildren = [...paragraph.children];
      nextParaChildren.splice(runIndex + 1, 0, inlineElement);
      const nextParagraph = new ParagraphElement(
        nextParaChildren,
        { ...paragraph.style },
        paragraph.numberingId,
        paragraph.numberingLevel,
        paragraph.numberingFormat,
        paragraph.numberingText,
        paragraph.numberingStart,
      );

      const nextCellChildren = [...cell.children];
      nextCellChildren[paragraphIndex] = nextParagraph;
      const nextCell = new TableCellElement(nextCellChildren, { ...cell.style }, cell.colSpan, cell.rowSpan, cell.verticalMerge);

      const nextRowChildren = [...row.children];
      nextRowChildren[cellIndex] = nextCell;
      const nextRow = new TableRowElement(nextRowChildren, { ...row.style }, row.isHeader);

      const nextTableRows = [...table.children];
      nextTableRows[rowIndex] = nextRow;
      const nextTable = new TableElement(nextTableRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);

      const nextBody = [...model.body];
      nextBody[tableIndex] = nextTable;
      return this.createModelWithBody(model, nextBody);
    }

    // 2-element path: [paragraphIndex, runIndex] — body-level paragraph
    const paragraphIndex = path[0];
    const runIndex = path[1];

    if (paragraphIndex < 0 || paragraphIndex >= model.body.length) {
      throw new Error(`insert inline command paragraph index out of range: ${paragraphIndex}`);
    }

    const target = model.body[paragraphIndex];
    if (target.type !== ElementType.Paragraph) {
      throw new Error('insert inline command target must be inside a paragraph.');
    }

    const paragraph = target as ParagraphElement;
    if (runIndex < 0 || runIndex >= paragraph.children.length) {
      throw new Error(`insert inline command run index out of range: ${runIndex}`);
    }

    const selectedChild = paragraph.children[runIndex];
    if (selectedChild.type !== ElementType.Run) {
      throw new Error('insert inline command target must be a run element.');
    }

    const nextChildren = [...paragraph.children];
    nextChildren.splice(runIndex + 1, 0, inlineElement);

    const nextParagraph = new ParagraphElement(
      nextChildren,
      { ...paragraph.style },
      paragraph.numberingId,
      paragraph.numberingLevel,
      paragraph.numberingFormat,
      paragraph.numberingText,
      paragraph.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[paragraphIndex] = nextParagraph;
    return this.createModelWithBody(model, nextBody);
  }

  private insertTableRow(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    if (path.length < 2) {
      throw new Error('insertTableRow path must include table and row indexes.');
    }

    const [tableIndex, rowIndex] = path;
    if (tableIndex < 0 || tableIndex >= model.body.length) {
      throw new Error(`insertTableRow table index out of range: ${tableIndex}`);
    }

    const tableCandidate = model.body[tableIndex];
    if (tableCandidate.type !== ElementType.Table) {
      throw new Error('insertTableRow target must be a table element.');
    }

    const table = tableCandidate as TableElement;
    if (rowIndex < -1 || rowIndex >= table.children.length) {
      throw new Error(`insertTableRow row index out of range: ${rowIndex}`);
    }

    const referenceIndex = rowIndex < 0 ? 0 : rowIndex;
    const referenceRow = table.children[referenceIndex];
    if (referenceRow.type !== ElementType.TableRow) {
      throw new Error('insertTableRow target must resolve to a table row element.');
    }

    const row = referenceRow as TableRowElement;
    const insertedRow = this.createEmptyTableRowFromReference(row);

    const nextRows = [...table.children];
    const insertIndex = rowIndex < 0 ? 0 : referenceIndex + 1;
    nextRows.splice(insertIndex, 0, insertedRow);

    const nextTable = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    const nextBody = [...model.body];
    nextBody[tableIndex] = nextTable;
    return this.createModelWithBody(model, nextBody);
  }

  private deleteTableRow(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    if (path.length < 2) {
      throw new Error('deleteTableRow path must include table and row indexes.');
    }

    const [tableIndex, rowIndex] = path;
    if (tableIndex < 0 || tableIndex >= model.body.length) {
      throw new Error(`deleteTableRow table index out of range: ${tableIndex}`);
    }

    const tableCandidate = model.body[tableIndex];
    if (tableCandidate.type !== ElementType.Table) {
      throw new Error('deleteTableRow target must be a table element.');
    }

    const table = tableCandidate as TableElement;
    if (rowIndex < 0 || rowIndex >= table.children.length) {
      throw new Error(`deleteTableRow row index out of range: ${rowIndex}`);
    }

    if (table.children.length <= 1) {
      throw new Error('deleteTableRow requires at least one remaining row.');
    }

    const row = table.children[rowIndex];
    if (row.type !== ElementType.TableRow) {
      throw new Error('deleteTableRow target must resolve to a table row element.');
    }

    const nextRows = [...table.children];
    nextRows.splice(rowIndex, 1);

    const nextTable = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    const nextBody = [...model.body];
    nextBody[tableIndex] = nextTable;
    return this.createModelWithBody(model, nextBody);
  }

  private createEmptyTableRowFromReference(referenceRow: TableRowElement): TableRowElement {
    const nextCells = referenceRow.children.map((child) => {
      if (child.type !== ElementType.TableCell) {
        return new TableCellElement(
          [new ParagraphElement([new RunElement('')])],
          this.normalizeTableCellStyle({}),
        );
      }

      const cell = child as TableCellElement;
      return new TableCellElement(
        [new ParagraphElement([new RunElement('')])],
        this.normalizeTableCellStyle({ ...cell.style }),
        cell.colSpan,
        cell.rowSpan,
        cell.verticalMerge,
      );
    });

    return new TableRowElement(nextCells, { ...referenceRow.style }, false, false, referenceRow.heightRule);
  }

  private addHyperlink(
    model: IDocumentModel,
    path: readonly number[],
    href: string,
    text?: string,
  ): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'addHyperlink');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Run) {
      throw new Error('addHyperlink target must be a run element.');
    }

    const run = target as RunElement;
    const hyperlinkText = text?.trim() ? text.trim() : run.text;
    const hyperlinkRun = new RunElement(hyperlinkText, { ...run.style });
    const hyperlink = new HyperlinkElement(href, [hyperlinkRun], {
      color: '#0563C1',
      textDecoration: 'underline',
    });

    const nextChildren = [...paragraph.children];
    nextChildren[childIndex] = hyperlink;
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private updateHyperlink(
    model: IDocumentModel,
    path: readonly number[],
    href: string,
    text?: string,
  ): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'updateHyperlink');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Hyperlink) {
      throw new Error('updateHyperlink target must be a hyperlink element.');
    }

    const hyperlink = target as HyperlinkElement;
    const nextChildren =
      text !== undefined
        ? [new RunElement(text, this.getHyperlinkRunStyle(hyperlink))]
        : hyperlink.children;

    if (hyperlink.href === href && this.areElementChildrenEqual(hyperlink.children, nextChildren)) {
      return model;
    }

    const nextParagraphChildren = [...paragraph.children];
    nextParagraphChildren[childIndex] = new HyperlinkElement(href, nextChildren, { ...hyperlink.style });
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextParagraphChildren);
  }

  private removeHyperlink(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'removeHyperlink');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Hyperlink) {
      throw new Error('removeHyperlink target must be a hyperlink element.');
    }

    const hyperlink = target as HyperlinkElement;
    const nextChildren = [...paragraph.children];
    nextChildren.splice(childIndex, 1, ...hyperlink.children);
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private setParagraphList(
    model: IDocumentModel,
    index: number,
    listType: ParagraphListType,
    level: number,
  ): IDocumentModel {
    if (index < 0 || index >= model.body.length) {
      throw new Error(`setParagraphList index out of range: ${index}`);
    }

    const target = model.body[index];
    if (target.type !== ElementType.Paragraph) {
      throw new Error('setParagraphList target must be a paragraph element.');
    }

    const paragraph = target as ParagraphElement;
    if (listType === 'none') {
      const nextParagraph = new ParagraphElement(paragraph.children, { ...paragraph.style });
      const nextBody = [...model.body];
      nextBody[index] = nextParagraph;
      return this.createModelWithBody(model, nextBody);
    }

    const normalizedLevel = Math.max(0, Math.floor(level));
    const numberingFormat = listType === 'decimal' ? 'decimal' : 'bullet';
    const numberingText = listType === 'decimal' ? '%1.' : '•';

    const nextParagraph = new ParagraphElement(
      paragraph.children,
      { ...paragraph.style },
      `manual-${listType}`,
      normalizedLevel,
      numberingFormat,
      numberingText,
      1,
    );

    const nextBody = [...model.body];
    nextBody[index] = nextParagraph;
    return this.createModelWithBody(model, nextBody);
  }

  private applyOnParagraphIndexes(
    model: IDocumentModel,
    indexes: readonly number[],
    updater: (model: IDocumentModel, index: number) => IDocumentModel,
  ): IDocumentModel {
    const normalizedIndexes = Array.from(new Set(indexes))
      .filter((index) => Number.isInteger(index))
      .sort((a, b) => a - b);

    let nextModel = model;
    for (const index of normalizedIndexes) {
      nextModel = updater(nextModel, index);
    }

    return nextModel;
  }

  private insertTableCell(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    if (path.length < 3) {
      throw new Error('insertTableCell path must include table, row, and cell indexes.');
    }

    const [tableIndex, rowIndex, cellIndex] = path;
    const row = this.resolveTableRow(model, tableIndex, rowIndex, 'insertTableCell');
    if (cellIndex < 0 || cellIndex >= row.children.length) {
      throw new Error(`insertTableCell cell index out of range: ${cellIndex}`);
    }

    const referenceCell = row.children[cellIndex];
    if (referenceCell.type !== ElementType.TableCell) {
      throw new Error('insertTableCell target must resolve to a table cell element.');
    }

    const cell = referenceCell as TableCellElement;
    const newCell = new TableCellElement(
      [new ParagraphElement([new RunElement('')])],
      this.normalizeTableCellStyle({ ...cell.style }),
      cell.colSpan,
    );
    const nextCells = [...row.children];
    nextCells.splice(cellIndex + 1, 0, newCell);

    return this.replaceTableRow(model, tableIndex, rowIndex, row, nextCells);
  }

  private deleteTableCell(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    if (path.length < 3) {
      throw new Error('deleteTableCell path must include table, row, and cell indexes.');
    }

    const [tableIndex, rowIndex, cellIndex] = path;
    const row = this.resolveTableRow(model, tableIndex, rowIndex, 'deleteTableCell');
    if (cellIndex < 0 || cellIndex >= row.children.length) {
      throw new Error(`deleteTableCell cell index out of range: ${cellIndex}`);
    }

    if (row.children.length <= 1) {
      throw new Error('deleteTableCell requires at least one remaining cell in the row.');
    }

    const targetCell = row.children[cellIndex];
    if (targetCell.type !== ElementType.TableCell) {
      throw new Error('deleteTableCell target must resolve to a table cell element.');
    }

    const nextCells = [...row.children];
    nextCells.splice(cellIndex, 1);
    return this.replaceTableRow(model, tableIndex, rowIndex, row, nextCells);
  }

  private mergeTableCells(
    model: IDocumentModel,
    tableIndex: number,
    cellPaths: ReadonlyArray<readonly [number, number]>,
  ): IDocumentModel {
    if (cellPaths.length < 2) {
      throw new Error('mergeTableCells requires at least two cells.');
    }

    const uniquePaths = Array.from(new Set(cellPaths.map(([r, c]) => `${r}.${c}`)))
      .map((key) => key.split('.').map((segment) => Number.parseInt(segment, 10)) as [number, number]);

    const rowIndexes = Array.from(new Set(uniquePaths.map(([rowIndex]) => rowIndex))).sort((a, b) => a - b);
    const columnIndexes = Array.from(new Set(uniquePaths.map(([, columnIndex]) => columnIndex))).sort((a, b) => a - b);
    const rowStart = rowIndexes[0];
    const rowEnd = rowIndexes[rowIndexes.length - 1];
    const colStart = columnIndexes[0];
    const colEnd = columnIndexes[columnIndexes.length - 1];

    for (let rowIndex = rowStart; rowIndex <= rowEnd; rowIndex++) {
      for (let columnIndex = colStart; columnIndex <= colEnd; columnIndex++) {
        if (!uniquePaths.some(([selectedRow, selectedCol]) => selectedRow === rowIndex && selectedCol === columnIndex)) {
          throw new Error('mergeTableCells requires a rectangular contiguous selection.');
        }
      }
    }

    const table = this.resolveTable(model, tableIndex, 'mergeTableCells');
    const nextRows = [...table.children] as TableRowElement[];
    const mergedWidth = colEnd - colStart + 1;
    const mergedHeight = rowEnd - rowStart + 1;

    const anchorRow = this.resolveTableRow(model, tableIndex, rowStart, 'mergeTableCells');
    const anchorCellCandidate = anchorRow.children[colStart];
    if (!anchorCellCandidate || anchorCellCandidate.type !== ElementType.TableCell) {
      throw new Error('mergeTableCells anchor must resolve to a table cell.');
    }

    const anchorCell = anchorCellCandidate as TableCellElement;
    const mergedChildren: IDocumentElement[] = [];
    uniquePaths
      .sort((a, b) => (a[0] - b[0]) || (a[1] - b[1]))
      .forEach(([rowIndex, columnIndex]) => {
        const row = this.resolveTableRow(model, tableIndex, rowIndex, 'mergeTableCells');
        const cell = row.children[columnIndex];
        if (!cell || cell.type !== ElementType.TableCell) {
          throw new Error('mergeTableCells selection contains a non-cell target.');
        }

        (cell as TableCellElement).children.forEach((child) => mergedChildren.push(child));
      });

    const nextAnchorCell = new TableCellElement(
      mergedChildren.length > 0 ? mergedChildren : [new ParagraphElement([new RunElement('')])],
      { ...anchorCell.style },
      mergedWidth,
      mergedHeight,
      mergedHeight > 1 ? 'restart' : anchorCell.verticalMerge,
    );

    for (let rowIndex = rowStart; rowIndex <= rowEnd; rowIndex++) {
      const row = this.resolveTableRow(model, tableIndex, rowIndex, 'mergeTableCells');
      const mutableCells = [...row.children] as TableCellElement[];

      if (rowIndex === rowStart) {
        mutableCells[colStart] = nextAnchorCell;
        mutableCells.splice(colStart + 1, mergedWidth - 1);
      } else {
        mutableCells[colStart] = new TableCellElement(
          [new ParagraphElement([new RunElement('')])],
          { ...(mutableCells[colStart] as TableCellElement).style },
          mergedWidth,
          1,
          'continue',
        );
        mutableCells.splice(colStart + 1, mergedWidth - 1);
      }

      nextRows[rowIndex] = new TableRowElement(mutableCells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    }

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private unmergeTableCell(
    model: IDocumentModel,
    tableIndex: number,
    rowIndex: number,
    cellIndex: number,
  ): IDocumentModel {
    const table = this.resolveTable(model, tableIndex, 'unmergeTableCell');
    const row = this.resolveTableRow(model, tableIndex, rowIndex, 'unmergeTableCell');
    const cellCandidate = row.children[cellIndex];
    if (!cellCandidate || cellCandidate.type !== ElementType.TableCell) {
      throw new Error('unmergeTableCell: target is not a table cell.');
    }

    const cell = cellCandidate as TableCellElement;
    const colSpan = cell.colSpan > 1 ? cell.colSpan : 1;
    const rowSpan = cell.rowSpan > 1 ? cell.rowSpan : 1;
    if (colSpan === 1 && rowSpan === 1) return model; // Nothing to unmerge.

    const nextRows = [...table.children] as TableRowElement[];

    for (let r = rowIndex; r < rowIndex + rowSpan; r++) {
      const targetRow = this.resolveTableRow(model, tableIndex, r, 'unmergeTableCell');
      const mutableCells = [...targetRow.children] as TableCellElement[];

      if (r === rowIndex) {
        // Replace anchor cell with colSpan=1 rowSpan=1 version.
        mutableCells[cellIndex] = new TableCellElement(
          cell.children,
          { ...cell.style },
          1,
          1,
          undefined,
        );
        // Re-insert the additional columns that were collapsed.
        const emptyCells = Array.from({ length: colSpan - 1 }, () =>
          new TableCellElement([new ParagraphElement([new RunElement('')])], { ...cell.style }, 1, 1, undefined),
        );
        mutableCells.splice(cellIndex + 1, 0, ...emptyCells);
      } else {
        // These rows had placeholder "continue" cells; replace them with real cells.
        const continueCellIdx = mutableCells.findIndex(
          (c, idx) => idx === cellIndex && (c as TableCellElement).verticalMerge === 'continue',
        );
        const insertAt = continueCellIdx >= 0 ? continueCellIdx : cellIndex;
        const realCells = Array.from({ length: colSpan }, () =>
          new TableCellElement([new ParagraphElement([new RunElement('')])], { ...cell.style }, 1, 1, undefined),
        );
        if (continueCellIdx >= 0) {
          mutableCells.splice(insertAt, 1, ...realCells);
        } else {
          mutableCells.splice(insertAt, 0, ...realCells);
        }
      }

      nextRows[r] = new TableRowElement(mutableCells, { ...targetRow.style }, targetRow.isHeader, targetRow.isFooter, targetRow.heightRule);
    }

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private mergeTableRows(model: IDocumentModel, tableIndex: number, rowIndexes: readonly number[]): IDocumentModel {
    const normalizedRows = Array.from(new Set(rowIndexes)).sort((a, b) => a - b);
    if (normalizedRows.length < 2) {
      throw new Error('mergeTableRows requires at least two rows.');
    }

    const table = this.resolveTable(model, tableIndex, 'mergeTableRows');
    for (let index = normalizedRows[0]; index <= normalizedRows[normalizedRows.length - 1]; index++) {
      if (!normalizedRows.includes(index)) {
        throw new Error('mergeTableRows requires contiguous row selection.');
      }
    }

    const topRow = this.resolveTableRow(model, tableIndex, normalizedRows[0], 'mergeTableRows');
    const columnCount = topRow.children.length;
    const nextRows = [...table.children] as TableRowElement[];

    for (let rowPointer = 1; rowPointer < normalizedRows.length; rowPointer++) {
      const row = this.resolveTableRow(model, tableIndex, normalizedRows[rowPointer], 'mergeTableRows');
      if (row.children.length !== columnCount) {
        throw new Error('mergeTableRows requires rows with matching column counts.');
      }
    }

    for (let columnIndex = 0; columnIndex < columnCount; columnIndex++) {
      const anchorCellCandidate = topRow.children[columnIndex];
      if (!anchorCellCandidate || anchorCellCandidate.type !== ElementType.TableCell) {
        throw new Error('mergeTableRows anchor cell is invalid.');
      }

      const anchorCell = anchorCellCandidate as TableCellElement;
      const nextAnchorCell = new TableCellElement(
        anchorCell.children,
        { ...anchorCell.style },
        anchorCell.colSpan,
        normalizedRows.length,
        'restart',
      );

      const topRowCells = [...(nextRows[normalizedRows[0]] as TableRowElement).children] as TableCellElement[];
      topRowCells[columnIndex] = nextAnchorCell;
      nextRows[normalizedRows[0]] = new TableRowElement(topRowCells, { ...topRow.style }, topRow.isHeader, topRow.isFooter, topRow.heightRule);

      for (let rowPointer = 1; rowPointer < normalizedRows.length; rowPointer++) {
        const rowIndex = normalizedRows[rowPointer];
        const row = this.resolveTableRow(model, tableIndex, rowIndex, 'mergeTableRows');
        const cells = [...row.children] as TableCellElement[];
        const currentCell = cells[columnIndex];
        if (!currentCell || currentCell.type !== ElementType.TableCell) {
          throw new Error('mergeTableRows selection contains a non-cell target.');
        }

        const typedCell = currentCell as TableCellElement;
        cells[columnIndex] = new TableCellElement(
          [new ParagraphElement([new RunElement('')])],
          { ...typedCell.style },
          typedCell.colSpan,
          1,
          'continue',
        );
        nextRows[rowIndex] = new TableRowElement(cells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
      }
    }

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private mergeTableColumns(model: IDocumentModel, tableIndex: number, columnIndexes: readonly number[]): IDocumentModel {
    const normalizedColumns = Array.from(new Set(columnIndexes)).sort((a, b) => a - b);
    if (normalizedColumns.length < 2) {
      throw new Error('mergeTableColumns requires at least two columns.');
    }

    for (let index = normalizedColumns[0]; index <= normalizedColumns[normalizedColumns.length - 1]; index++) {
      if (!normalizedColumns.includes(index)) {
        throw new Error('mergeTableColumns requires contiguous column selection.');
      }
    }

    const table = this.resolveTable(model, tableIndex, 'mergeTableColumns');
    const startColumn = normalizedColumns[0];
    const width = normalizedColumns.length;
    const nextRows: TableRowElement[] = table.children.map((rowCandidate, rowIndex) => {
      if (rowCandidate.type !== ElementType.TableRow) {
        throw new Error(`mergeTableColumns target row at ${rowIndex} is invalid.`);
      }

      const row = rowCandidate as TableRowElement;
      if (row.children.length <= normalizedColumns[normalizedColumns.length - 1]) {
        throw new Error('mergeTableColumns selection exceeds row width.');
      }

      const anchorCandidate = row.children[startColumn];
      if (!anchorCandidate || anchorCandidate.type !== ElementType.TableCell) {
        throw new Error('mergeTableColumns anchor cell is invalid.');
      }

      const anchor = anchorCandidate as TableCellElement;
      const mergedChildren: IDocumentElement[] = [];
      for (const columnIndex of normalizedColumns) {
        const cell = row.children[columnIndex];
        if (!cell || cell.type !== ElementType.TableCell) {
          throw new Error('mergeTableColumns selection contains a non-cell target.');
        }

        (cell as TableCellElement).children.forEach((child) => mergedChildren.push(child));
      }

      const cells = [...row.children] as TableCellElement[];
      cells[startColumn] = new TableCellElement(
        mergedChildren.length > 0 ? mergedChildren : [new ParagraphElement([new RunElement('')])],
        { ...anchor.style },
        width,
        anchor.rowSpan,
        anchor.verticalMerge,
      );
      cells.splice(startColumn + 1, width - 1);
      return new TableRowElement(cells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    });

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private insertTableColumn(model: IDocumentModel, tableIndex: number, columnIndex: number): IDocumentModel {
    const table = this.resolveTable(model, tableIndex, 'insertTableColumn');
    const nextRows = table.children.map((rowCandidate, rowIndex) => {
      if (rowCandidate.type !== ElementType.TableRow) {
        throw new Error(`insertTableColumn target row at ${rowIndex} is invalid.`);
      }

      const row = rowCandidate as TableRowElement;
      if (columnIndex < -1 || columnIndex >= row.children.length) {
        throw new Error(`insertTableColumn column index out of range: ${columnIndex}`);
      }

      const referenceIndex = columnIndex < 0 ? 0 : columnIndex;
      const referenceCell = row.children[referenceIndex];
      if (referenceCell.type !== ElementType.TableCell) {
        throw new Error('insertTableColumn reference target must be a table cell.');
      }

      const cell = referenceCell as TableCellElement;
      const insertedCell = new TableCellElement(
        [new ParagraphElement([new RunElement('')])],
        this.normalizeTableCellStyle({ ...cell.style }),
      );
      const cells = [...row.children];
      const insertIndex = columnIndex < 0 ? 0 : referenceIndex + 1;
      cells.splice(insertIndex, 0, insertedCell);
      return new TableRowElement(cells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    });

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private deleteTableColumn(model: IDocumentModel, tableIndex: number, columnIndex: number): IDocumentModel {
    const table = this.resolveTable(model, tableIndex, 'deleteTableColumn');
    const nextRows = table.children.map((rowCandidate, rowIndex) => {
      if (rowCandidate.type !== ElementType.TableRow) {
        throw new Error(`deleteTableColumn target row at ${rowIndex} is invalid.`);
      }

      const row = rowCandidate as TableRowElement;
      if (row.children.length <= 1) {
        throw new Error('deleteTableColumn requires at least one remaining column.');
      }

      if (columnIndex < 0 || columnIndex >= row.children.length) {
        throw new Error(`deleteTableColumn column index out of range: ${columnIndex}`);
      }

      const targetCell = row.children[columnIndex];
      if (targetCell.type !== ElementType.TableCell) {
        throw new Error('deleteTableColumn target must resolve to a table cell.');
      }

      const cells = [...row.children];
      cells.splice(columnIndex, 1);
      return new TableRowElement(cells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    });

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);

    return this.createModelWithBody(model, nextBody);
  }

  private setTableColumnWidth(model: IDocumentModel, tableIndex: number, columnIndex: number, width: string): IDocumentModel {
    const table = this.resolveTable(model, tableIndex, 'setTableColumnWidth');
    const nextWidths = [...table.columnWidths];
    if (columnIndex < 0) {
      throw new Error(`setTableColumnWidth column index out of range: ${columnIndex}`);
    }

    while (nextWidths.length <= columnIndex) {
      nextWidths.push('120pt');
    }

    nextWidths[columnIndex] = width;
    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement([...table.children], { ...table.style }, nextWidths, table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private setTableRowHeight(
    model: IDocumentModel,
    tableIndex: number,
    rowIndex: number,
    height: string | null,
    heightRule?: 'auto' | 'atLeast' | 'exact',
  ): IDocumentModel {
    const table = this.resolveTable(model, tableIndex, 'setTableRowHeight');
    const row = this.resolveTableRow(model, tableIndex, rowIndex, 'setTableRowHeight');
    const nextStyle = { ...row.style };
    if (height === null) {
      delete nextStyle.height;
    } else {
      nextStyle.height = height;
    }

    const nextRows = [...table.children] as TableRowElement[];
    nextRows[rowIndex] = new TableRowElement([...row.children], nextStyle, row.isHeader, row.isFooter, heightRule ?? row.heightRule);

    const nextBody = [...model.body];
    nextBody[tableIndex] = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    return this.createModelWithBody(model, nextBody);
  }

  private setHeaderFooterText(
    model: IDocumentModel,
    target: 'header' | 'footer',
    variant: 'default' | 'first' | 'even',
    text: string,
    sectionIndex?: number,
  ): IDocumentModel {
    const replacement = [new ParagraphElement([new RunElement(text)])] as IDocumentElement[];

    if (typeof sectionIndex === 'number' && model.sections && model.sections[sectionIndex]) {
      const nextSections = [...model.sections] as IDocumentSection[];
      const section = nextSections[sectionIndex];
      const nextHeaders = this.updateHeaderFooterSet(section.headers, variant, replacement);
      const nextFooters = this.updateHeaderFooterSet(section.footers, variant, replacement);

      nextSections[sectionIndex] = {
        ...section,
        headers: target === 'header' ? nextHeaders : section.headers,
        footers: target === 'footer' ? nextFooters : section.footers,
      };

      return new DocumentModel(
        model.body,
        model.headers,
        model.footers,
        model.hasFirstPageHeaderFooter,
        model.hasEvenOddHeaderFooter,
        model.layout,
        nextSections,
        model.comments,
        model.footnotes,
        model.endnotes,
        model.themeColorMap,
        model.themeFontMap,
        model.coverPageRanges,
        model.attachedTemplate,
      );
    }

    const nextHeaders = this.updateHeaderFooterSet(model.headers, variant, replacement);
    const nextFooters = this.updateHeaderFooterSet(model.footers, variant, replacement);

    return new DocumentModel(
      model.body,
      target === 'header' ? nextHeaders : model.headers,
      target === 'footer' ? nextFooters : model.footers,
      model.hasFirstPageHeaderFooter,
      model.hasEvenOddHeaderFooter,
      model.layout,
      model.sections,
      model.comments,
      model.footnotes,
      model.endnotes,
      model.themeColorMap,
      model.themeFontMap,
      model.coverPageRanges,
      model.attachedTemplate,
    );
  }

  private updateHeaderFooterSet(
    source: IHeaderFooterSet,
    variant: 'default' | 'first' | 'even',
    elements: IDocumentElement[],
  ): IHeaderFooterSet {
    if (variant === 'default') {
      return { ...source, default: elements };
    }

    if (variant === 'first') {
      return { ...source, first: elements };
    }

    return { ...source, even: elements };
  }

  private resolveParagraphChild(
    model: IDocumentModel,
    path: readonly number[],
    commandName: string,
  ): { paragraph: ParagraphElement; paragraphIndex: number; childIndex: number } {
    if (path.length < 2) {
      throw new Error(`${commandName} path must include paragraph and child indexes.`);
    }

    const paragraphIndex = path[0];
    const childIndex = path[1];
    if (paragraphIndex < 0 || paragraphIndex >= model.body.length) {
      throw new Error(`${commandName} paragraph index out of range: ${paragraphIndex}`);
    }

    const target = model.body[paragraphIndex];
    if (target.type !== ElementType.Paragraph) {
      throw new Error(`${commandName} target must be inside a paragraph.`);
    }

    const paragraph = target as ParagraphElement;
    if (childIndex < 0 || childIndex >= paragraph.children.length) {
      throw new Error(`${commandName} child index out of range: ${childIndex}`);
    }

    return { paragraph, paragraphIndex, childIndex };
  }

  private replaceParagraph(
    model: IDocumentModel,
    paragraph: ParagraphElement,
    paragraphIndex: number,
    nextChildren: IDocumentElement[],
  ): IDocumentModel {
    const nextParagraph = new ParagraphElement(
      nextChildren,
      { ...paragraph.style },
      paragraph.numberingId,
      paragraph.numberingLevel,
      paragraph.numberingFormat,
      paragraph.numberingText,
      paragraph.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[paragraphIndex] = nextParagraph;
    return this.createModelWithBody(model, nextBody);
  }

  private moveImage(model: IDocumentModel, fromPath: readonly number[], toPath: readonly number[]): IDocumentModel {
    if (fromPath.length < 2 || toPath.length < 2) {
      throw new Error('moveImage requires source and destination paragraph child paths.');
    }

    const fromParagraphIndex = fromPath[0];
    const fromChildIndex = fromPath[1];
    const toParagraphIndex = toPath[0];
    const toChildIndex = toPath[1];

    const fromParagraphCandidate = model.body[fromParagraphIndex];
    const toParagraphCandidate = model.body[toParagraphIndex];
    if (!fromParagraphCandidate || fromParagraphCandidate.type !== ElementType.Paragraph) {
      throw new Error('moveImage source must be inside a paragraph.');
    }

    if (!toParagraphCandidate || toParagraphCandidate.type !== ElementType.Paragraph) {
      throw new Error('moveImage destination must be inside a paragraph.');
    }

    const fromParagraph = fromParagraphCandidate as ParagraphElement;
    const toParagraph = toParagraphCandidate as ParagraphElement;
    if (fromChildIndex < 0 || fromChildIndex >= fromParagraph.children.length) {
      throw new Error(`moveImage source child index out of range: ${fromChildIndex}`);
    }

    const imageCandidate = fromParagraph.children[fromChildIndex];
    if (imageCandidate.type !== ElementType.Image) {
      throw new Error('moveImage source child must be an image element.');
    }

    const clampedTargetIndex = Math.max(0, Math.min(toParagraph.children.length, toChildIndex));
    if (fromParagraphIndex === toParagraphIndex && (clampedTargetIndex === fromChildIndex || clampedTargetIndex === fromChildIndex + 1)) {
      return model;
    }

    const nextBody = [...model.body];
    const nextFromChildren = [...fromParagraph.children];
    const [image] = nextFromChildren.splice(fromChildIndex, 1);

    const nextToChildren = fromParagraphIndex === toParagraphIndex ? nextFromChildren : [...toParagraph.children];
    const insertionIndex = fromParagraphIndex === toParagraphIndex && clampedTargetIndex > fromChildIndex
      ? clampedTargetIndex - 1
      : clampedTargetIndex;
    nextToChildren.splice(insertionIndex, 0, image);

    nextBody[fromParagraphIndex] = new ParagraphElement(
      nextFromChildren,
      { ...fromParagraph.style },
      fromParagraph.numberingId,
      fromParagraph.numberingLevel,
      fromParagraph.numberingFormat,
      fromParagraph.numberingText,
      fromParagraph.numberingStart,
    );

    if (fromParagraphIndex === toParagraphIndex) {
      nextBody[fromParagraphIndex] = new ParagraphElement(
        nextToChildren,
        { ...fromParagraph.style },
        fromParagraph.numberingId,
        fromParagraph.numberingLevel,
        fromParagraph.numberingFormat,
        fromParagraph.numberingText,
        fromParagraph.numberingStart,
      );
    } else {
      nextBody[toParagraphIndex] = new ParagraphElement(
        nextToChildren,
        { ...toParagraph.style },
        toParagraph.numberingId,
        toParagraph.numberingLevel,
        toParagraph.numberingFormat,
        toParagraph.numberingText,
        toParagraph.numberingStart,
      );
    }

    return this.createModelWithBody(model, nextBody);
  }

  private moveChart(model: IDocumentModel, fromPath: readonly number[], toPath: readonly number[]): IDocumentModel {
    if (fromPath.length < 2 || toPath.length < 2) {
      throw new Error('moveChart requires source and destination paragraph child paths.');
    }

    const fromParagraphIndex = fromPath[0];
    const fromChildIndex = fromPath[1];
    const toParagraphIndex = toPath[0];
    const toChildIndex = toPath[1];

    const fromParagraphCandidate = model.body[fromParagraphIndex];
    const toParagraphCandidate = model.body[toParagraphIndex];
    if (!fromParagraphCandidate || fromParagraphCandidate.type !== ElementType.Paragraph) {
      throw new Error('moveChart source must be inside a paragraph.');
    }

    if (!toParagraphCandidate || toParagraphCandidate.type !== ElementType.Paragraph) {
      throw new Error('moveChart destination must be inside a paragraph.');
    }

    const fromParagraph = fromParagraphCandidate as ParagraphElement;
    const toParagraph = toParagraphCandidate as ParagraphElement;
    if (fromChildIndex < 0 || fromChildIndex >= fromParagraph.children.length) {
      throw new Error(`moveChart source child index out of range: ${fromChildIndex}`);
    }

    const chartCandidate = fromParagraph.children[fromChildIndex];
    if (chartCandidate.type !== ElementType.Chart) {
      throw new Error('moveChart source child must be a chart element.');
    }

    const clampedTargetIndex = Math.max(0, Math.min(toParagraph.children.length, toChildIndex));
    if (fromParagraphIndex === toParagraphIndex && (clampedTargetIndex === fromChildIndex || clampedTargetIndex === fromChildIndex + 1)) {
      return model;
    }

    const nextBody = [...model.body];
    const nextFromChildren = [...fromParagraph.children];
    const [chart] = nextFromChildren.splice(fromChildIndex, 1);

    const nextToChildren = fromParagraphIndex === toParagraphIndex ? nextFromChildren : [...toParagraph.children];
    const insertionIndex = fromParagraphIndex === toParagraphIndex && clampedTargetIndex > fromChildIndex
      ? clampedTargetIndex - 1
      : clampedTargetIndex;
    nextToChildren.splice(insertionIndex, 0, chart);

    nextBody[fromParagraphIndex] = new ParagraphElement(
      nextFromChildren,
      { ...fromParagraph.style },
      fromParagraph.numberingId,
      fromParagraph.numberingLevel,
      fromParagraph.numberingFormat,
      fromParagraph.numberingText,
      fromParagraph.numberingStart,
    );

    if (fromParagraphIndex === toParagraphIndex) {
      nextBody[fromParagraphIndex] = new ParagraphElement(
        nextToChildren,
        { ...fromParagraph.style },
        fromParagraph.numberingId,
        fromParagraph.numberingLevel,
        fromParagraph.numberingFormat,
        fromParagraph.numberingText,
        fromParagraph.numberingStart,
      );
    } else {
      nextBody[toParagraphIndex] = new ParagraphElement(
        nextToChildren,
        { ...toParagraph.style },
        toParagraph.numberingId,
        toParagraph.numberingLevel,
        toParagraph.numberingFormat,
        toParagraph.numberingText,
        toParagraph.numberingStart,
      );
    }

    return this.createModelWithBody(model, nextBody);
  }

  private resizeImage(model: IDocumentModel, path: readonly number[], widthPx: number, heightPx: number): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'resizeImage');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Image) {
      throw new Error('resizeImage target must be an image element.');
    }

    const image = target as ImageElement;
    const nextWidth = Math.max(8, Math.round(widthPx));
    const nextHeight = Math.max(8, Math.round(heightPx));
    const nextStyle = {
      ...image.style,
      width: `${nextWidth}px`,
      height: `${nextHeight}px`,
    };

    if (this.areStylesEqual(image.style, nextStyle)) {
      return model;
    }

    const nextChildren = [...paragraph.children];
    nextChildren[childIndex] = new ImageElement(image.src, image.alt, nextStyle);
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private deleteImage(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'deleteImage');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Image) {
      throw new Error('deleteImage target must be an image element.');
    }

    const nextChildren = [...paragraph.children];
    nextChildren.splice(childIndex, 1);
    if (nextChildren.length === 0) {
      nextChildren.push(new RunElement(''));
    }

    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private deleteShape(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    return this.deleteInlineElement(model, path, ElementType.Shape, 'deleteShape target must be a shape element.');
  }

  private deleteChart(model: IDocumentModel, path: readonly number[]): IDocumentModel {
    return this.deleteInlineElement(model, path, ElementType.Chart, 'deleteChart target must be a chart element.');
  }

  private deleteInlineElement(
    model: IDocumentModel,
    path: readonly number[],
    expectedType: ElementType,
    errorMessage: string,
  ): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'deleteInlineElement');
    const target = paragraph.children[childIndex];
    if (target.type !== expectedType) {
      throw new Error(errorMessage);
    }

    const nextChildren = [...paragraph.children];
    nextChildren.splice(childIndex, 1);
    if (nextChildren.length === 0) {
      nextChildren.push(new RunElement(''));
    }

    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private rotateImage(model: IDocumentModel, path: readonly number[], degrees: number): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'rotateImage');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Image) {
      throw new Error('rotateImage target must be an image element.');
    }

    const image = target as ImageElement;
    const nextRotation = ((degrees % 360) + 360) % 360;
    if (nextRotation === image.rotation) return model;

    const nextChildren = [...paragraph.children];
    nextChildren[childIndex] = new ImageElement(image.src, image.alt, { ...image.style }, nextRotation);
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private rotateShape(model: IDocumentModel, path: readonly number[], degrees: number): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'rotateShape');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Shape) {
      throw new Error('rotateShape target must be a shape element.');
    }

    const shape = target as ShapeElement;
    const nextRotation = ((degrees % 360) + 360) % 360;
    if (nextRotation === shape.rotation) return model;

    const nextChildren = [...paragraph.children];
    nextChildren[childIndex] = new ShapeElement(
      shape.richText,
      { ...shape.style },
      shape.geometry,
      shape.hasArrowHead,
      shape.hasArrowTail,
      nextRotation,
      shape.flipH,
      shape.flipV,
    );
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private rotateChart(model: IDocumentModel, path: readonly number[], degrees: number): IDocumentModel {
    const nextRotation = ((degrees % 360) + 360) % 360;
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Chart) {
        throw new Error('rotateChart target must be a chart element.');
      }
      const chart = element as ChartElement;
      if (nextRotation === chart.rotation) {
        return element;
      }
      return new ChartElement(chart.chartData, { ...chart.style }, chart.userChart, nextRotation);
    });
    return this.createModelWithBody(model, nextBody);
  }

  private resizeShape(model: IDocumentModel, path: readonly number[], widthPx: number, heightPx: number): IDocumentModel {
    const { paragraph, paragraphIndex, childIndex } = this.resolveParagraphChild(model, path, 'resizeShape');
    const target = paragraph.children[childIndex];
    if (target.type !== ElementType.Shape) {
      throw new Error('resizeShape target must be a shape element.');
    }

    const shape = target as ShapeElement;
    const nextChildren = [...paragraph.children];
    nextChildren[childIndex] = new ShapeElement(
      shape.richText,
      { ...shape.style, width: `${widthPx}px`, height: `${heightPx}px` },
      shape.geometry,
      shape.hasArrowHead,
      shape.hasArrowTail,
      shape.rotation,
      shape.flipH,
      shape.flipV,
    );
    return this.replaceParagraph(model, paragraph, paragraphIndex, nextChildren);
  }

  private resizeChart(model: IDocumentModel, path: readonly number[], widthPx: number, heightPx: number): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Chart) {
        throw new Error('resizeChart target must be a chart element.');
      }
      const target = element as ChartElement;
      return new ChartElement(
        target.chartData,
        { ...target.style, width: `${widthPx}px`, height: `${heightPx}px` },
        target.userChart,
        target.rotation,
      );
    });
    return this.createModelWithBody(model, nextBody);
  }

  private updateChartData(model: IDocumentModel, path: readonly number[], userChart: import('@/shared/chart/types').StaticUserChart): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Chart) {
        throw new Error('updateChart target must be a chart element.');
      }
      const target = element as ChartElement;
      return new ChartElement(target.chartData, { ...target.style }, userChart, target.rotation);
    });
    return this.createModelWithBody(model, nextBody);
  }

  private setShapeFillColor(model: IDocumentModel, path: readonly number[], color: string): IDocumentModel {
    return this.updateShapeStyle(model, path, {
      backgroundColor: color,
      gradientStartColor: undefined,
      gradientEndColor: undefined,
      gradientAngle: undefined,
      backgroundImage: undefined,
    });
  }

  private setShapeStrokeColor(model: IDocumentModel, path: readonly number[], color: string): IDocumentModel {
    return this.updateShapeStyle(model, path, {
      borderColor: color,
      borderTop: this.composeBorder('2px', 'solid', color),
      borderRight: this.composeBorder('2px', 'solid', color),
      borderBottom: this.composeBorder('2px', 'solid', color),
      borderLeft: this.composeBorder('2px', 'solid', color),
    });
  }

  private setShapeStrokeStyle(model: IDocumentModel, path: readonly number[], style: 'none' | 'solid' | 'dash' | 'dot'): IDocumentModel {
    const normalizedStyle = style === 'dot' ? 'dotted' : style === 'dash' ? 'dashed' : style;
    const nextBorderColor = this.resolveShapeStrokeColor(model, path);
    const nextBorderWidth = style === 'none' ? '0px' : '2px';

    return this.updateShapeStyle(model, path, {
      borderDash: style,
      borderStyle: normalizedStyle,
      borderTop: this.composeBorder(nextBorderWidth, normalizedStyle, nextBorderColor),
      borderRight: this.composeBorder(nextBorderWidth, normalizedStyle, nextBorderColor),
      borderBottom: this.composeBorder(nextBorderWidth, normalizedStyle, nextBorderColor),
      borderLeft: this.composeBorder(nextBorderWidth, normalizedStyle, nextBorderColor),
    });
  }

  private updateShapeStyle(model: IDocumentModel, path: readonly number[], patch: Partial<IStyleProperties>): IDocumentModel {
    const nextBody = this.updateElementAtPath(model.body, path, (element) => {
      if (element.type !== ElementType.Shape) {
        throw new Error('shape style update target must be a shape element.');
      }

      const shape = element as ShapeElement;
      const nextStyle = { ...shape.style, ...patch };
      if (this.areStylesEqual(shape.style, nextStyle)) {
        return shape;
      }

      return new ShapeElement(
        shape.richText,
        nextStyle,
        shape.geometry,
        shape.hasArrowHead,
        shape.hasArrowTail,
        shape.rotation,
        shape.flipH,
        shape.flipV,
        shape.arrowHeadType,
        shape.arrowTailType,
        shape.customPath,
        shape.adjustValues,
      );
    });
    return this.createModelWithBody(model, nextBody);
  }

  private composeBorder(width: string, style: string, color: string): string {
    return `${width} ${style} ${color}`;
  }

  private resolveShapeStrokeColor(model: IDocumentModel, path: readonly number[]): string {
    const target = this.resolveElementAtPath(model, path);
    if (!target || target.type !== ElementType.Shape) {
      return '#1e40af';
    }

    const shape = target as ShapeElement;
    return shape.style.borderColor
      ?? this.parseBorderColor(shape.style.borderTop)
      ?? '#1e40af';
  }

  private parseBorderColor(border?: string): string | null {
    if (!border || border.trim().length === 0) {
      return null;
    }

    const parts = border.trim().split(/\s+/);
    if (parts.length < 3) {
      return null;
    }

    return parts[parts.length - 1] ?? null;
  }

  private insertElementInParagraph(
    model: IDocumentModel,
    paragraphIndex: number,
    afterChildIndex: number,
    element: IDocumentElement,
  ): IDocumentModel {
    if (paragraphIndex < 0 || paragraphIndex >= model.body.length) {
      throw new Error(`insertElement: paragraphIndex out of range: ${paragraphIndex}`);
    }

    const paragraph = model.body[paragraphIndex];
    if (paragraph.type !== ElementType.Paragraph) {
      throw new Error('insertElement target body element must be a paragraph.');
    }

    const para = paragraph as ParagraphElement;
    const nextChildren = [...para.children];
    const insertAt = afterChildIndex < 0 ? 0 : afterChildIndex + 1;
    nextChildren.splice(insertAt, 0, element);
    return this.replaceParagraph(model, para, paragraphIndex, nextChildren);
  }

  private insertBodyElements(
    model: IDocumentModel,
    index: number,
    elements: readonly IDocumentElement[],
  ): IDocumentModel {
    if (elements.length === 0) return model;
    const nextBody = [...model.body];
    nextBody.splice(index, 0, ...elements);
    return this.createModelWithBody(model, nextBody);
  }

  private insertCoverPage(
    model: IDocumentModel,
    index: number,
    layout: 'classic' | 'minimal' | 'sidebar' = 'classic',
    title?: string,
    subtitle?: string,
    author?: string,
    dateText?: string,
  ): IDocumentModel {
    const safeIndex = Math.max(0, Math.min(index, model.body.length));
    const resolvedTitle = title?.trim() || 'Document Title';
    const resolvedSubtitle = subtitle?.trim() || 'Subtitle';
    const resolvedAuthor = author?.trim();
    const resolvedDate = dateText?.trim() || new Date().toLocaleDateString();

    const coverBodyElements = this.buildCoverPageBodyElements(layout, resolvedTitle, resolvedSubtitle, resolvedAuthor, resolvedDate);
    const coverPageElements: IDocumentElement[] = [...coverBodyElements, new ParagraphElement([new PageBreakElement()])];

    const nextBody = [...model.body];
    nextBody.splice(safeIndex, 0, ...coverPageElements);

    const shiftedRanges = this.shiftCoverPageRangesOnInsert(model.coverPageRanges, safeIndex, coverPageElements.length);
    const nextCoverPageRanges = [
      ...shiftedRanges,
      { startBodyIndex: safeIndex, endBodyIndex: safeIndex + Math.max(0, coverBodyElements.length - 1) },
    ].sort((left, right) => left.startBodyIndex - right.startBodyIndex);

    return this.createModelWithBody(model, nextBody, nextCoverPageRanges);
  }

  private buildCoverPageBodyElements(
    layout: 'classic' | 'minimal' | 'sidebar',
    title: string,
    subtitle: string,
    author?: string,
    dateText?: string,
  ): IDocumentElement[] {
    const identityLine = [author, dateText].filter((entry) => typeof entry === 'string' && entry.length > 0).join(' • ');

    if (layout === 'minimal') {
      return [
        new ParagraphElement([
          new RunElement(title, { fontSize: '24pt', fontWeight: '700' }),
        ], {
          textAlign: 'left',
          marginTop: '96pt',
          marginBottom: '14pt',
        }),
        new ParagraphElement([
          new RunElement(subtitle, { fontSize: '13pt', color: '#555555' }),
        ], {
          textAlign: 'left',
          marginBottom: '16pt',
        }),
        ...(identityLine.length > 0
          ? [new ParagraphElement([
            new RunElement(identityLine, { fontSize: '10pt', color: '#777777' }),
          ], {
            textAlign: 'left',
            marginBottom: '18pt',
          })]
          : []),
      ];
    }

    if (layout === 'sidebar') {
      return [
        new ParagraphElement([
          new RunElement(title, { fontSize: '30pt', fontWeight: '700', color: '#1f3b73' }),
        ], {
          textAlign: 'left',
          marginTop: '120pt',
          marginLeft: '24pt',
          paddingLeft: '16pt',
          borderLeft: '4pt solid #1f3b73',
          marginBottom: '14pt',
        }),
        new ParagraphElement([
          new RunElement(subtitle, { fontSize: '14pt', color: '#44516b' }),
        ], {
          textAlign: 'left',
          marginLeft: '24pt',
          marginBottom: '18pt',
        }),
        ...(identityLine.length > 0
          ? [new ParagraphElement([
            new RunElement(identityLine, { fontSize: '10pt', color: '#64748b' }),
          ], {
            textAlign: 'left',
            marginLeft: '24pt',
            marginBottom: '20pt',
          })]
          : []),
      ];
    }

    return [
      new ParagraphElement([
        new RunElement(title, {
          fontSize: '28pt',
          fontWeight: '700',
        }),
      ], {
        textAlign: 'center',
        marginTop: '160pt',
        marginBottom: '18pt',
      }),
      new ParagraphElement([
        new RunElement(subtitle, {
          fontSize: '14pt',
          color: '#666666',
        }),
      ], {
        textAlign: 'center',
        marginBottom: '18pt',
      }),
      ...(identityLine.length > 0
        ? [new ParagraphElement([
          new RunElement(identityLine, {
            fontSize: '10pt',
            color: '#888888',
          }),
        ], {
          textAlign: 'center',
          marginBottom: '24pt',
        })]
        : []),
    ];
  }

  private shiftCoverPageRangesOnInsert(
    ranges: IDocumentModel['coverPageRanges'],
    index: number,
    count: number,
  ): Array<{ startBodyIndex: number; endBodyIndex: number }> {
    if (!ranges || ranges.length === 0 || count === 0) {
      return [];
    }

    return ranges.map((range) => {
      if (index <= range.startBodyIndex) {
        return {
          startBodyIndex: range.startBodyIndex + count,
          endBodyIndex: range.endBodyIndex + count,
        };
      }

      if (index <= range.endBodyIndex + 1) {
        return {
          startBodyIndex: range.startBodyIndex,
          endBodyIndex: range.endBodyIndex + count,
        };
      }

      return { ...range };
    });
  }

  private resolveTableRow(
    model: IDocumentModel,
    tableIndex: number,
    rowIndex: number,
    commandName: string,
  ): TableRowElement {
    if (tableIndex < 0 || tableIndex >= model.body.length) {
      throw new Error(`${commandName} table index out of range: ${tableIndex}`);
    }

    const tableCandidate = model.body[tableIndex];
    if (tableCandidate.type !== ElementType.Table) {
      throw new Error(`${commandName} target must be a table element.`);
    }

    const table = tableCandidate as TableElement;
    if (rowIndex < 0 || rowIndex >= table.children.length) {
      throw new Error(`${commandName} row index out of range: ${rowIndex}`);
    }

    const rowCandidate = table.children[rowIndex];
    if (rowCandidate.type !== ElementType.TableRow) {
      throw new Error(`${commandName} target row must be a table row element.`);
    }

    return rowCandidate as TableRowElement;
  }

  private resolveTable(model: IDocumentModel, tableIndex: number, commandName: string): TableElement {
    if (tableIndex < 0 || tableIndex >= model.body.length) {
      throw new Error(`${commandName} table index out of range: ${tableIndex}`);
    }

    const tableCandidate = model.body[tableIndex];
    if (tableCandidate.type !== ElementType.Table) {
      throw new Error(`${commandName} target must be a table element.`);
    }

    return tableCandidate as TableElement;
  }

  private replaceTableRow(
    model: IDocumentModel,
    tableIndex: number,
    rowIndex: number,
    row: TableRowElement,
    nextCells: IDocumentElement[],
  ): IDocumentModel {
    const table = model.body[tableIndex] as TableElement;
    const nextRow = new TableRowElement(nextCells, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    const nextRows = [...table.children];
    nextRows[rowIndex] = nextRow;
    const nextTable = new TableElement(nextRows, { ...table.style }, [...table.columnWidths], table.tableStyleId);

    const nextBody = [...model.body];
    nextBody[tableIndex] = nextTable;
    return this.createModelWithBody(model, nextBody);
  }

  private getHyperlinkRunStyle(hyperlink: HyperlinkElement): IStyleProperties {
    const runChild = hyperlink.children.find((child) => child.type === ElementType.Run) as RunElement | undefined;
    return runChild ? { ...runChild.style } : {};
  }

  private areElementChildrenEqual(a: readonly IDocumentElement[], b: readonly IDocumentElement[]): boolean {
    if (a.length !== b.length) {
      return false;
    }

    for (let i = 0; i < a.length; i++) {
      if (a[i] !== b[i]) {
        return false;
      }
    }

    return true;
  }

  private updateElementAtPath(
    body: readonly IDocumentElement[],
    path: readonly number[],
    updater: (element: IDocumentElement) => IDocumentElement,
  ): IDocumentElement[] {
    if (path.length === 0) {
      throw new Error('Path cannot be empty.');
    }

    const [bodyIndex, ...childPath] = path;
    if (bodyIndex < 0 || bodyIndex >= body.length) {
      throw new Error(`Path body index out of range: ${bodyIndex}`);
    }

    const target = body[bodyIndex];
    const nextElement = this.updateElementRecursive(target, childPath, updater);
    if (nextElement === target) {
      return [...body];
    }

    const nextBody = [...body];
    nextBody[bodyIndex] = nextElement;
    return nextBody;
  }

  private updateElementRecursive(
    element: IDocumentElement,
    childPath: readonly number[],
    updater: (element: IDocumentElement) => IDocumentElement,
  ): IDocumentElement {
    if (childPath.length === 0) {
      return updater(element);
    }

    const [childIndex, ...nextChildPath] = childPath;
    if (childIndex < 0 || childIndex >= element.children.length) {
      throw new Error(`Path child index out of range: ${childIndex}`);
    }

    const currentChild = element.children[childIndex];
    const nextChild = this.updateElementRecursive(currentChild, nextChildPath, updater);
    if (nextChild === currentChild) {
      return element;
    }

    const nextChildren = [...element.children];
    nextChildren[childIndex] = nextChild;
    return this.cloneElementWithChildren(element, nextChildren);
  }

  private cloneElementWithChildren(element: IDocumentElement, children: IDocumentElement[]): IDocumentElement {
    if (element.type === ElementType.Paragraph) {
      const paragraph = element as ParagraphElement;
      return new ParagraphElement(
        children,
        { ...paragraph.style },
        paragraph.numberingId,
        paragraph.numberingLevel,
        paragraph.numberingFormat,
        paragraph.numberingText,
        paragraph.numberingStart,
      );
    }

    if (element.type === ElementType.Table) {
      const table = element as TableElement;
      return new TableElement(children, { ...table.style }, [...table.columnWidths], table.tableStyleId);
    }

    if (element.type === ElementType.TableRow) {
      const row = element as TableRowElement;
      return new TableRowElement(children, { ...row.style }, row.isHeader, row.isFooter, row.heightRule);
    }

    if (element.type === ElementType.TableCell) {
      const cell = element as TableCellElement;
      return new TableCellElement(children, { ...cell.style }, cell.colSpan, cell.rowSpan, cell.verticalMerge);
    }

    if (element.type === ElementType.Hyperlink) {
      const hyperlink = element as HyperlinkElement;
      return new HyperlinkElement(hyperlink.href, children, { ...hyperlink.style });
    }

    throw new Error(`Element type ${element.type} does not support child updates.`);
  }

  private normalizeTableCellStyle(style: IStyleProperties): IStyleProperties {
    return {
      ...style,
      borderTop: style.borderTop ?? DocumentEditSession.DEFAULT_TABLE_CELL_BORDER,
      borderRight: style.borderRight ?? DocumentEditSession.DEFAULT_TABLE_CELL_BORDER,
      borderBottom: style.borderBottom ?? DocumentEditSession.DEFAULT_TABLE_CELL_BORDER,
      borderLeft: style.borderLeft ?? DocumentEditSession.DEFAULT_TABLE_CELL_BORDER,
    };
  }

  private applyHeaderLevelToChildRuns(element: IDocumentElement, level: HeaderStyleLevel): IDocumentElement {
    if (element.type === ElementType.Run) {
      const run = element as RunElement;
      return new RunElement(run.text, this.getRunStyleForHeaderLevel(run.style, level));
    }

    if (element.children.length === 0) {
      return element;
    }

    const nextChildren = element.children.map((child) => this.applyHeaderLevelToChildRuns(child, level));
    return this.cloneElementWithChildren(element, nextChildren);
  }

  private getParagraphStyleForHeaderLevel(style: IStyleProperties, level: HeaderStyleLevel): IStyleProperties {
    const nextStyle = { ...style };

    if (level === 'heading1') {
      nextStyle.marginTop = '12pt';
      nextStyle.marginBottom = '8pt';
      return nextStyle;
    }

    if (level === 'heading2') {
      nextStyle.marginTop = '10pt';
      nextStyle.marginBottom = '7pt';
      return nextStyle;
    }

    if (level === 'heading3') {
      nextStyle.marginTop = '8pt';
      nextStyle.marginBottom = '6pt';
      return nextStyle;
    }

    delete nextStyle.marginTop;
    delete nextStyle.marginBottom;
    return nextStyle;
  }

  private getRunStyleForHeaderLevel(style: IStyleProperties, level: HeaderStyleLevel): IStyleProperties {
    const nextStyle = { ...style };

    if (level === 'heading1') {
      nextStyle.fontWeight = '700';
      nextStyle.fontSize = '24pt';
      return nextStyle;
    }

    if (level === 'heading2') {
      nextStyle.fontWeight = '700';
      nextStyle.fontSize = '18pt';
      return nextStyle;
    }

    if (level === 'heading3') {
      nextStyle.fontWeight = '700';
      nextStyle.fontSize = '14pt';
      return nextStyle;
    }

    delete nextStyle.fontWeight;
    delete nextStyle.fontSize;
    return nextStyle;
  }

  private getToggledStyle(
    style: IStyleProperties,
    command: InlineStyleCommand,
    enabled?: boolean,
  ): IStyleProperties {
    const nextStyle: IStyleProperties = { ...style };
    
    if (command === 'bold') {
      const isActive = nextStyle.fontWeight === '700' || nextStyle.fontWeight === 'bold';
      const shouldEnable = enabled ?? !isActive;
      if (shouldEnable) {
        nextStyle.fontWeight = '700';
      } else {
        delete nextStyle.fontWeight;
      }
      return nextStyle;
    }

    if (command === 'italic') {
      const isActive = nextStyle.fontStyle === 'italic';
      const shouldEnable = enabled ?? !isActive;
      if (shouldEnable) {
        nextStyle.fontStyle = 'italic';
      } else {
        delete nextStyle.fontStyle;
      }
      return nextStyle;
    }

    if (command === 'underline' || command === 'strikethrough') {
      const decorationType = command === 'underline' ? 'underline' : 'line-through';
      const currentDecoration = (nextStyle.textDecoration ?? '').toLowerCase();
      const decorations = currentDecoration.split(/\s+/).filter(d => d.length > 0);
      const hasDecoration = decorations.includes(decorationType);
      const shouldEnable = enabled ?? !hasDecoration;
      
      if (shouldEnable) {
        if (!hasDecoration) {
          decorations.push(decorationType);
        }
      } else {
        const index = decorations.indexOf(decorationType);
        if (index >= 0) {
          decorations.splice(index, 1);
        }
      }
      
      if (decorations.length > 0) {
        nextStyle.textDecoration = decorations.join(' ');
      } else {
        delete nextStyle.textDecoration;
      }
      return nextStyle;
    }

    if (command === 'subscript') {
      const isActive = nextStyle.verticalAlign === 'sub';
      const shouldEnable = enabled ?? !isActive;
      if (shouldEnable) {
        nextStyle.verticalAlign = 'sub';
      } else {
        delete nextStyle.verticalAlign;
      }
      return nextStyle;
    }

    if (command === 'superscript') {
      const isActive = nextStyle.verticalAlign === 'super';
      const shouldEnable = enabled ?? !isActive;
      if (shouldEnable) {
        nextStyle.verticalAlign = 'super';
      } else {
        delete nextStyle.verticalAlign;
      }
      return nextStyle;
    }

    return nextStyle;
  }

  private areStylesEqual(a: IStyleProperties, b: IStyleProperties): boolean {
    const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
    for (const key of keys) {
      const typedKey = key as keyof IStyleProperties;
      if (a[typedKey] !== b[typedKey]) {
        return false;
      }
    }
    return true;
  }

  private createModelWithBody(
    model: IDocumentModel,
    body: IDocumentElement[],
    coverPageRanges: IDocumentModel['coverPageRanges'] = this.rebaseCoverPageRangesForBodyMutation(
      model.body,
      body,
      model.coverPageRanges,
    ),
  ): IDocumentModel {
    return new DocumentModel(
      body,
      model.headers,
      model.footers,
      model.hasFirstPageHeaderFooter,
      model.hasEvenOddHeaderFooter,
      model.layout,
      model.sections,
      model.comments,
      model.footnotes,
      model.endnotes,
      model.themeColorMap,
      model.themeFontMap,
      coverPageRanges,
      model.attachedTemplate,
      model.themeFormatScheme,
      model.namedStyles,
    );
  }

  private rebaseCoverPageRangesForBodyMutation(
    previousBody: readonly IDocumentElement[],
    nextBody: readonly IDocumentElement[],
    ranges?: ReadonlyArray<{ startBodyIndex: number; endBodyIndex: number }>,
  ): IDocumentModel['coverPageRanges'] {
    if (!ranges || ranges.length === 0 || previousBody.length === nextBody.length) {
      return ranges;
    }

    const commonPrefixLength = this.findCommonPrefixLength(previousBody, nextBody);
    const commonSuffixLength = this.findCommonSuffixLength(previousBody, nextBody, commonPrefixLength);

    if (nextBody.length > previousBody.length) {
      const insertCount = nextBody.length - previousBody.length;
      return ranges.map((range) => {
        if (commonPrefixLength <= range.startBodyIndex) {
          return {
            startBodyIndex: range.startBodyIndex + insertCount,
            endBodyIndex: range.endBodyIndex + insertCount,
          };
        }

        if (commonPrefixLength <= range.endBodyIndex + 1) {
          return {
            startBodyIndex: range.startBodyIndex,
            endBodyIndex: range.endBodyIndex + insertCount,
          };
        }

        return { ...range };
      });
    }

    const deleteCount = previousBody.length - nextBody.length;
    const deleteStart = commonPrefixLength;
    const deleteEnd = previousBody.length - commonSuffixLength - 1;

    return ranges
      .map((range) => {
        if (range.endBodyIndex < deleteStart) {
          return { ...range };
        }

        if (range.startBodyIndex > deleteEnd) {
          return {
            startBodyIndex: range.startBodyIndex - deleteCount,
            endBodyIndex: range.endBodyIndex - deleteCount,
          };
        }

        const overlapBefore = Math.max(0, deleteStart - range.startBodyIndex);
        const overlapAfter = Math.max(0, range.endBodyIndex - deleteEnd);
        const nextStart = range.startBodyIndex;
        const nextEnd = nextStart + overlapBefore + overlapAfter - 1;
        if (nextEnd < nextStart) {
          return null;
        }

        return {
          startBodyIndex: nextStart,
          endBodyIndex: nextEnd,
        };
      })
      .filter((range): range is { startBodyIndex: number; endBodyIndex: number } => range !== null)
      .map((range) => ({
        startBodyIndex: Math.max(0, range.startBodyIndex),
        endBodyIndex: Math.max(0, range.endBodyIndex),
      }));
  }

  private findCommonPrefixLength(previousBody: readonly IDocumentElement[], nextBody: readonly IDocumentElement[]): number {
    let prefix = 0;
    const max = Math.min(previousBody.length, nextBody.length);
    while (prefix < max && previousBody[prefix] === nextBody[prefix]) {
      prefix++;
    }
    return prefix;
  }

  private findCommonSuffixLength(
    previousBody: readonly IDocumentElement[],
    nextBody: readonly IDocumentElement[],
    commonPrefixLength: number,
  ): number {
    let suffix = 0;
    const prevLast = previousBody.length - 1;
    const nextLast = nextBody.length - 1;
    while (
      prevLast - suffix >= commonPrefixLength &&
      nextLast - suffix >= commonPrefixLength &&
      previousBody[prevLast - suffix] === nextBody[nextLast - suffix]
    ) {
      suffix++;
    }
    return suffix;
  }

  private deleteBodyElement(model: IDocumentModel, index: number): IDocumentModel {
    if (index < 0 || index >= model.body.length) {
      throw new Error(`deleteBodyElement index out of range: ${index}`);
    }

    const nextBody = [...model.body];
    nextBody.splice(index, 1);

    if (nextBody.length === 0) {
      nextBody.push(new ParagraphElement([new RunElement('')]));
    }

    return this.createModelWithBody(model, nextBody);
  }

  private deleteRange(
    model: IDocumentModel,
    startParagraphIndex: number,
    startRunIndex: number,
    startCharOffset: number,
    endParagraphIndex: number,
    endRunIndex: number,
    endCharOffset: number,
  ): IDocumentModel {
    if (
      startParagraphIndex < 0 || startParagraphIndex >= model.body.length
      || endParagraphIndex < 0 || endParagraphIndex >= model.body.length
    ) {
      return model;
    }

    const startBodyEl = model.body[startParagraphIndex];
    const endBodyEl = model.body[endParagraphIndex];

    if (startBodyEl.type !== ElementType.Paragraph || endBodyEl.type !== ElementType.Paragraph) {
      return model;
    }

    const startParagraph = startBodyEl as ParagraphElement;
    const endParagraph = endBodyEl as ParagraphElement;

    const clampedStartRunIndex = Math.min(Math.max(0, startRunIndex), startParagraph.children.length - 1);
    const clampedEndRunIndex = Math.min(Math.max(0, endRunIndex), endParagraph.children.length - 1);

    // Runs that are entirely before the selection start — kept unchanged.
    const startRunsBefore = startParagraph.children.slice(0, clampedStartRunIndex);

    // The run at the selection start boundary, truncated to text before the offset.
    const startChild = startParagraph.children[clampedStartRunIndex];
    let partialStartRun: IDocumentElement | null = null;
    if (startChild?.type === ElementType.Run) {
      const run = startChild as RunElement;
      const textBefore = run.text.slice(0, startCharOffset);
      partialStartRun = new RunElement(textBefore, { ...run.style });
    } else {
      // Non-run inline element at the boundary — keep it if the offset is 0 (selection starts after).
      partialStartRun = startCharOffset === 0 ? null : (startChild ?? null);
    }

    // The run at the selection end boundary, truncated to text after the offset.
    const endChild = endParagraph.children[clampedEndRunIndex];
    let partialEndRun: IDocumentElement | null = null;
    if (endChild?.type === ElementType.Run) {
      const run = endChild as RunElement;
      const textAfter = run.text.slice(endCharOffset);
      if (textAfter.length > 0) {
        partialEndRun = new RunElement(textAfter, { ...run.style });
      }
    }

    // Runs that are entirely after the selection end — kept unchanged.
    const endRunsAfter = endParagraph.children.slice(clampedEndRunIndex + 1);

    const mergedChildren: IDocumentElement[] = [
      ...startRunsBefore,
      ...(partialStartRun ? [partialStartRun] : []),
      ...(partialEndRun ? [partialEndRun] : []),
      ...endRunsAfter,
    ];

    if (mergedChildren.length === 0) {
      mergedChildren.push(new RunElement(''));
    }

    const mergedParagraph = new ParagraphElement(
      mergedChildren,
      { ...startParagraph.style },
      startParagraph.numberingId,
      startParagraph.numberingLevel,
      startParagraph.numberingFormat,
      startParagraph.numberingText,
      startParagraph.numberingStart,
    );

    const nextBody = [...model.body];
    nextBody[startParagraphIndex] = mergedParagraph;
    // Remove all body elements from startParagraphIndex+1 through endParagraphIndex (inclusive).
    nextBody.splice(startParagraphIndex + 1, endParagraphIndex - startParagraphIndex);

    return this.createModelWithBody(model, nextBody);
  }

  private setSectionColumns(
    model: IDocumentModel,
    paragraphIndex: number,
    columnCount: number,
    columnGapPx?: number,
    columnSeparator?: boolean,
  ): IDocumentModel {
    const sections = model.sections;
    const sectionIndex = sections
      ? sections.findIndex((s) => paragraphIndex >= s.startBodyIndex && paragraphIndex <= s.endBodyIndex)
      : -1;

    if (sections && sectionIndex >= 0) {
      const section = sections[sectionIndex];
      const nextLayout = {
        ...(section.layout ?? model.layout ?? {}),
        columnCount,
        columnGapPx: columnGapPx ?? section.layout?.columnGapPx,
        columnSeparator: columnSeparator ?? section.layout?.columnSeparator,
      } as IDocumentLayout;
      const nextSection = { ...section, layout: nextLayout };
      const nextSections = [...sections];
      nextSections[sectionIndex] = nextSection;
      return { ...model, sections: nextSections };
    }

    const nextLayout = {
      ...(model.layout ?? {}),
      columnCount,
      columnGapPx: columnGapPx ?? model.layout?.columnGapPx,
      columnSeparator: columnSeparator ?? model.layout?.columnSeparator,
    } as IDocumentLayout;
    return { ...model, layout: nextLayout };
  }

  private applyNamedStyle(
    model: IDocumentModel,
    indexes: readonly number[],
    styleId: string,
  ): IDocumentModel {
    const namedStyle = model.namedStyles?.get(styleId);
    // If the style definition is not found, we still tag the paragraphs with the styleId
    // so that the selection state reflects the chosen style even for new/minimal documents.

    const nextBody = [...model.body];
    for (const index of indexes) {
      const candidate = nextBody[index];
      if (!candidate || candidate.type !== ElementType.Paragraph) continue;

      const para = candidate as ParagraphElement;
      const nextStyle = namedStyle?.paragraphProperties
        ? { ...para.style, ...namedStyle.paragraphProperties }
        : { ...para.style };

      nextBody[index] = new ParagraphElement(
        para.children,
        nextStyle,
        para.numberingId,
        para.numberingLevel,
        para.numberingFormat,
        para.numberingText,
        para.numberingStart,
        para.tabStops,
        para.bookmarkNames,
        para.numberingFont,
        styleId,
      );
    }

    return this.createModelWithBody(model, nextBody);
  }

  private updateNamedStyle(
    model: IDocumentModel,
    styleId: string,
    name?: string,
    paragraphProperties?: Partial<IStyleProperties>,
    runProperties?: Partial<IStyleProperties>,
  ): IDocumentModel {
    if (!model.namedStyles) return model;
    const existing = model.namedStyles.get(styleId);
    if (!existing) return model;

    const updated = {
      ...existing,
      ...(name !== undefined ? { name } : {}),
      ...(paragraphProperties !== undefined ? { paragraphProperties: { ...existing.paragraphProperties, ...paragraphProperties } } : {}),
      ...(runProperties !== undefined ? { runProperties: { ...existing.runProperties, ...runProperties } } : {}),
    };

    const nextStyles = new Map(model.namedStyles);
    nextStyles.set(styleId, updated);
    return { ...model, namedStyles: nextStyles };
  }

  private createNamedStyle(
    model: IDocumentModel,
    id: string,
    name: string,
    basedOn?: string,
    paragraphProperties?: Partial<IStyleProperties>,
    runProperties?: Partial<IStyleProperties>,
  ): IDocumentModel {
    if (model.namedStyles?.has(id)) return model;
    const nextStyles = new Map(model.namedStyles ?? []);
    nextStyles.set(id, { id, name, type: 'paragraph', basedOn, paragraphProperties, runProperties });
    return { ...model, namedStyles: nextStyles };
  }
}
