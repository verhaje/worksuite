import { ZipExtractor, XmlParser, DocumentParser } from './parsers';
import { HtmlDocumentRenderer } from './renderers';
import { DocumentService, WordDocumentSaver } from './services';
import { App, ViewportProfileManager } from './ui';
import './styles.css';

/**
 * Application bootstrap — composition root.
 * Dependency Inversion: all concrete implementations are wired here.
 */
function bootstrap(): void {
  const rootElement = document.getElementById('app');
  if (!rootElement) {
    throw new Error('Root element #app not found');
  }

  // Wire up dependencies (Dependency Inversion principle)
  const zipExtractor = new ZipExtractor();
  const xmlParser = new XmlParser();
  const documentParser = new DocumentParser(zipExtractor, xmlParser);
  const documentRenderer = new HtmlDocumentRenderer();
  const documentSaver = new WordDocumentSaver(zipExtractor, xmlParser);
  const documentService = new DocumentService(documentParser, documentRenderer, documentSaver);
  const viewportProfileManager = new ViewportProfileManager(rootElement);

  viewportProfileManager.start();

  // Start the application
  new App(rootElement, documentService);
}

document.addEventListener('DOMContentLoaded', bootstrap);
