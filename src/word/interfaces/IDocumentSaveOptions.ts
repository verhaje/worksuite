export interface IDocumentSaveOptions {
  /**
   * When true, include docProps/core.xml and docProps/app.xml in exported .docx files.
   * Defaults to false.
   */
  readonly includeBasicDocumentProperties?: boolean;

  /**
   * Optional metadata values used when includeBasicDocumentProperties is true.
   */
  readonly title?: string;
  readonly subject?: string;
  readonly description?: string;
  readonly keywords?: string;
  readonly creator?: string;
  readonly company?: string;
  readonly manager?: string;
  readonly category?: string;
}
