import {
  inspectPackage,
  mount,
  type PackageEntries,
  readPackage,
  readPackageResponse,
  ZipReadError,
} from '../../vendor/reader/mount.js';
import { requestAccessToken } from '../auth/msal-token-client';
import {
  type DriveItemRef,
  getDriveItemPermissions,
} from '../onedrive/onedrive-api';
import { fetchEditableDriveFile } from '../onedrive/onedrive-download';
import { publishElpxThumbnail } from '../onedrive/onedrive-thumbnail';
import {
  closeEditor,
  requiredElement,
  setEditorTitle,
} from '../ui/editor-shell';
import { formatError, StatusView } from '../ui/status';
import {
  renderErrorCard,
  renderLegacyCard,
  renderViewerPage,
} from '../ui/viewer-shell';
import { renderEditorMode } from './open-editor';
import { setOpenMode } from './open-url';

export interface ViewerModeContext {
  ref: DriveItemRef;
}

export async function renderViewerMode(
  root: HTMLElement,
  ctx: ViewerModeContext,
): Promise<void> {
  renderViewerPage(root, 'Connecting to Microsoft OneDrive…');
  const status = new StatusView(requiredElement(root, '#status'));
  const authButton = requiredElement(
    root,
    '#authorize-open',
  ) as HTMLButtonElement;
  const editButton = requiredElement(root, '#edit-file') as HTMLButtonElement;
  const closeButton = requiredElement(
    root,
    '#back-to-drive',
  ) as HTMLButtonElement;
  const host = requiredElement(root, '#viewer-host');

  let dispose: (() => void) | undefined;
  let transitionToEditor: (() => Promise<void>) | null = null;

  editButton.disabled = true;

  closeButton.addEventListener('click', () => closeEditor());

  editButton.addEventListener('click', () => {
    if (!transitionToEditor) {
      return;
    }
    editButton.disabled = true;
    void transitionToEditor().catch((error: unknown) => {
      editButton.disabled = false;
      status.set(formatError(error), 'error');
    });
  });

  authButton.addEventListener('click', () => {
    authButton.disabled = true;
    void openInViewer(true).catch((error: unknown) => {
      authButton.disabled = false;
      status.set(formatError(error), 'error');
    });
  });

  void attemptSilentOpen();

  async function attemptSilentOpen(): Promise<void> {
    authButton.disabled = true;
    try {
      await openInViewer(false);
    } catch (error) {
      if (authButton.hidden) {
        status.set(formatError(error), 'error');
        return;
      }
      authButton.disabled = false;
      status.set('Click "Authorize and open" to preview this file.');
    }
  }

  async function openInViewer(interactive: boolean): Promise<void> {
    status.set('Requesting Microsoft authorization…');
    const token = await requestAccessToken({
      interactive,
      prompt: interactive ? 'select_account' : 'none',
    });
    authButton.hidden = true;

    status.set('Fetching OneDrive metadata…');
    const { metadata, response } = await fetchEditableDriveFile({
      token,
      ref: ctx.ref,
    });
    setEditorTitle(root, metadata.name);

    const isLegacyElp = isLegacyElpFilename(metadata.name);
    const permissions = getDriveItemPermissions(metadata);
    const canEdit = isLegacyElp ? true : permissions.canEdit;
    editButton.disabled = !canEdit;
    if (!canEdit) {
      editButton.title =
        'You do not have permission to edit this file in OneDrive.';
    }

    let bytes: Blob | undefined;
    transitionToEditor = async () => {
      status.set('Opening editor…');
      closePreview();
      host.replaceChildren();
      setOpenMode('editor');
      await renderEditorMode(root, {
        ref: ctx.ref,
        prefetched: bytes ? { metadata, bytes } : undefined,
      });
    };

    status.set('Reading package…');
    let entries: PackageEntries | undefined;
    let indexEntry: string | null = null;
    let legacy = isLegacyElp;
    let message = 'The file could not be read as a valid eXeLearning package.';
    try {
      bytes = await readPackageResponse(response);
      ({ entries } = await readPackage(bytes));
      ({ indexEntry, legacy } = inspectPackage(entries, metadata.name));
      message = 'The package does not contain an index.html.';
      void publishElpxThumbnail({ token, ref: ctx.ref, entries });
    } catch (error) {
      if (!(error instanceof ZipReadError)) throw error;
      if (error.code === 'PACKAGE_TOO_LARGE') {
        message = 'The package is too large to preview.';
      }
    }

    if (!indexEntry || !entries || !bytes) {
      if (legacy) {
        renderLegacyCard(host, {
          filename: metadata.name,
          message:
            'This file is from an older version of eXeLearning and cannot be previewed. Click Edit to open it in the editor.',
        });
        status.set('Legacy file — click Edit to migrate it.', 'warning');
      } else {
        renderErrorCard(host, message);
        status.set(message, 'error');
      }
      return;
    }

    closePreview();
    const iframe = document.createElement('iframe');
    iframe.className = 'viewer-frame';
    iframe.title = metadata.name;
    host.replaceChildren(iframe);
    dispose = mount(iframe, {
      entries,
      indexEntry,
      filename: metadata.name,
      bytes,
    });
    status.set('Preview loaded.', 'success');
  }

  function closePreview(): void {
    dispose?.();
    dispose = undefined;
  }

  window.addEventListener('beforeunload', closePreview);
}

function isLegacyElpFilename(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith('.elp') && !lower.endsWith('.elpx');
}
