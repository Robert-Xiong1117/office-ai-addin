import {
  TrackChangesUnsupportedError,
  UnsupportedOperationError,
  type WriteOptions,
  type DocumentCapabilities,
  type OfficeDocumentAdapter,
  type SelectionContext,
} from './types';

/**
 * PowerPoint adapter — placeholder built on the Common API (get/setSelectedDataAsync),
 * which works across all PowerPoint versions. Deck-wide reading and comments are left
 * for a future iteration using the PowerPointApi requirement sets.
 */
export class PowerPointDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'powerpoint' as const;
  readonly isLive = true;
  readonly capabilities: DocumentCapabilities = {
    readSelection: true,
    readDocument: false,
    replaceSelection: true,
    insertAfterSelection: false,
    addComment: false,
    trackChanges: false,
  };

  getSelectedText(): Promise<string> {
    return new Promise((resolve, reject) => {
      Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(String(res.value ?? ''));
        else reject(new Error(res.error?.message ?? 'Failed to read selection'));
      });
    });
  }

  getDocumentText(): Promise<string> {
    return Promise.reject(new UnsupportedOperationError('powerpoint', 'getDocumentText'));
  }

  async getSelectionContext(): Promise<SelectionContext> {
    return { before: '', selection: await this.getSelectedText(), after: '' };
  }

  replaceSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) return Promise.reject(new TrackChangesUnsupportedError('powerpoint'));
    return new Promise((resolve, reject) => {
      Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(res.error?.message ?? 'Failed to write selection'));
      });
    });
  }

  insertAfterSelection(): Promise<void> {
    return Promise.reject(new UnsupportedOperationError('powerpoint', 'insertAfterSelection'));
  }

  addComment(): Promise<void> {
    return Promise.reject(new UnsupportedOperationError('powerpoint', 'addComment'));
  }
}
