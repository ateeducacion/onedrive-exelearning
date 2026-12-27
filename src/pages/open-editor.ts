import { StaticEditorFrame } from '../../vendor/reader/EmbeddingClient.js';
import { requestAccessToken } from '../auth/msal-token-client';
import { APP_BASE_URL, EDITOR_INDEX_PATH, ELPX_MIME_TYPE } from '../config';
import {
  createDriveItem,
  type DriveItem,
  type DriveItemRef,
  getDriveItemPermissions,
} from '../onedrive/onedrive-api';
import { fetchEditableDriveFile } from '../onedrive/onedrive-download';
import type { OpenedDriveFileSnapshot } from '../onedrive/onedrive-state';
import { publishElpxThumbnail } from '../onedrive/onedrive-thumbnail';
import { saveDriveFile } from '../onedrive/onedrive-upload';
import { confirmOverwriteRemoteChange, SavingModal } from '../ui/dialogs';
import {
  closeEditor,
  renderEditorPage,
  requiredElement,
  setEditorTitle,
} from '../ui/editor-shell';
import { formatError, StatusView } from '../ui/status';

export interface EditorModeContext {
  ref: DriveItemRef;
  prefetched?: {
    metadata: DriveItem;
    bytes: Blob;
  };
}

export async function renderEditorMode(
  root: HTMLElement,
  ctx: EditorModeContext,
): Promise<void> {
  renderEditorPage(root, 'Connecting to Microsoft OneDrive…');
  const status = new StatusView(requiredElement(root, '#status'));
  const openButton = requiredElement(
    root,
    '#authorize-open',
  ) as HTMLButtonElement;
  const closeButton = requiredElement(
    root,
    '#back-to-drive',
  ) as HTMLButtonElement;

  closeButton.addEventListener('click', () => closeEditor());

  openButton.addEventListener('click', () => {
    openButton.disabled = true;
    void openFromDrive(true).catch((error: unknown) => {
      openButton.disabled = false;
      status.set(formatError(error), 'error');
    });
  });

  void attemptSilentOpen();

  async function attemptSilentOpen(): Promise<void> {
    openButton.disabled = true;
    try {
      await openFromDrive(false);
    } catch (error) {
      if (openButton.hidden) {
        status.set(formatError(error), 'error');
        return;
      }
      openButton.disabled = false;
      status.set('Click "Authorize and open" to continue.');
    }
  }

  async function openFromDrive(interactive: boolean): Promise<void> {
    status.set('Requesting Microsoft authorization…');
    const token = await requestAccessToken({
      interactive,
      prompt: interactive ? 'select_account' : 'none',
    });
    openButton.hidden = true;

    let metadata: DriveItem;
    let bytes: Blob | Response;
    if (ctx.prefetched) {
      ({ metadata, bytes } = ctx.prefetched);
    } else {
      status.set('Fetching OneDrive metadata…');
      const fetched = await fetchEditableDriveFile({
        token,
        ref: ctx.ref,
      });
      metadata = fetched.metadata;
      bytes = fetched.response;
    }

    await openEditor(
      root,
      status,
      token,
      metadata,
      await bytes.arrayBuffer(),
      ctx.ref.driveId,
    );
  }
}

export async function openEditor(
  root: HTMLElement,
  status: StatusView,
  token: string,
  initial: DriveItem,
  bytes: ArrayBuffer,
  driveId?: string,
  created = false,
): Promise<void> {
  const button = requiredElement(root, '#save-drive') as HTMLButtonElement;
  const saving = new SavingModal();
  const legacy = /\.elp$/i.test(initial.name);
  const targetName = initial.name.replace(/\.elp$/i, '.elpx');
  let file = initial;
  let loaded = false;
  let dirty = false;
  setEditorTitle(root, targetName);
  if (created) updateAddress();
  status.set('Loading eXeLearning editor…');
  const editor = new StaticEditorFrame(requiredElement(root, '#editor-host'));
  try {
    await editor.load(EDITOR_INDEX_PATH);
    editor.onMessage(message => {
      if (
        message.type === 'EXELEARNING_READY' ||
        message.type === 'DOCUMENT_LOAD_ERROR'
      ) {
        loaded = false;
        button.disabled = true;
        status.set(
          'The editor restarted. Reopen this file to save changes.',
          'error',
        );
      }
      if (
        message.type === 'EXELEARNING_EVENT' &&
        message.event === 'PROJECT_DIRTY'
      ) {
        dirty = true;
        if (loaded) status.set('Unsaved changes.', 'warning');
      }
      if (message.type === 'REQUEST_SAVE') button.click();
    });
    status.set('Opening…');
    await editor.openFile({ bytes, filename: initial.name });
  } catch (error) {
    editor.destroy();
    throw error;
  }

  if (!legacy && !getDriveItemPermissions(initial).canEdit) {
    status.set('Opened in read-only mode.', 'warning');
    return;
  }
  loaded = true;
  button.disabled = false;
  if (legacy) {
    status.set(
      'Opened legacy file. Saving will create a new .elpx in the same folder.',
      'warning',
    );
  } else {
    status.set(created ? 'Created.' : 'Opened.', 'success');
  }
  if (dirty) status.set('Unsaved changes.', 'warning');
  button.addEventListener('click', () => void save());
  window.addEventListener('beforeunload', event => {
    if (dirty) event.preventDefault();
  });

  function updateAddress() {
    const url = new URL(window.location.href);
    url.pathname = `${APP_BASE_URL}open/`;
    url.searchParams.delete('folderId');
    url.searchParams.set('mode', 'editor');
    url.searchParams.set('itemId', file.id);
    const drive = file.parentReference?.driveId ?? driveId;
    if (drive) url.searchParams.set('driveId', drive);
    window.history.replaceState(null, '', url);
  }

  async function save(): Promise<void> {
    if (!loaded || button.disabled) return;
    button.disabled = true;
    saving.showSaving();
    try {
      status.set('Requesting updated .elpx from the editor…');
      const project = await editor.requestSave();
      const convert = legacy && file.id === initial.id;
      let saved: DriveItem | undefined;
      if (convert) {
        const parent = initial.parentReference;
        if (!parent?.id)
          throw new Error(
            'Cannot create the new .elpx: the OneDrive parent folder is unknown.',
          );
        status.set('Creating in OneDrive…');
        saved = await createDriveItem({
          token,
          parent: { itemId: parent.id, driveId: parent.driveId ?? driveId },
          name: targetName,
          bytes: project.bytes,
          mimeType: ELPX_MIME_TYPE,
          conflictBehavior: 'rename',
        });
      } else {
        status.set('Checking for remote changes…');
        const snapshot: OpenedDriveFileSnapshot = {
          itemId: file.id,
          driveId: file.parentReference?.driveId ?? driveId,
          name: file.name,
          eTag: file.eTag,
          cTag: file.cTag,
          lastModifiedDateTime: file.lastModifiedDateTime,
        };
        saved = await saveDriveFile({
          token,
          snapshot,
          bytes: project.bytes,
          resolveConflict: () => confirmOverwriteRemoteChange(file.name),
        });
      }
      if (!saved) {
        status.set('Save cancelled.', 'warning');
        saving.hide();
        return;
      }

      // A conflict copy or converted ELP becomes the target of every subsequent operation.
      driveId =
        saved.parentReference?.driveId ??
        file.parentReference?.driveId ??
        driveId;
      file = saved;
      updateAddress();
      setEditorTitle(root, file.name);
      dirty = !(await project.confirm().catch(() => false));
      saving.hide();
      if (loaded) {
        status.set(
          dirty
            ? 'Saved to OneDrive. Check for unsaved changes.'
            : 'Saved to OneDrive.',
          dirty ? 'warning' : 'success',
        );
      }
      void publishElpxThumbnail({
        token,
        ref: { itemId: file.id, driveId },
        bytes: project.bytes,
      });
    } catch (error) {
      saving.showError(formatError(error));
      status.set(formatError(error), 'error');
    } finally {
      button.disabled = !loaded;
    }
  }
}
