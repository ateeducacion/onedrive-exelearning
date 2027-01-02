import { requestAccessToken } from '../auth/msal-token-client';
import { BLANK_TEMPLATE_PATH, ELPX_MIME_TYPE } from '../config';
import {
  createDriveItem,
  type DriveItemRef,
  listDriveChildren,
} from '../onedrive/onedrive-api';
import {
  type OneDriveCreateState,
  parseOneDriveStateFromParams,
} from '../onedrive/onedrive-state';
import {
  closeEditor,
  renderEditorPage,
  requiredElement,
} from '../ui/editor-shell';
import { formatError, StatusView } from '../ui/status';
import { openEditor } from './open-editor';

export async function renderCreate(root: HTMLElement): Promise<void> {
  const params = new URLSearchParams(window.location.search);
  const state = parseOneDriveStateFromParams(params, 'create');
  if (state.action !== 'create') {
    throw new Error('This endpoint only supports OneDrive create actions.');
  }
  const createState = state;
  cleanCreateUrl(createState);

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

  openButton.textContent = 'Authorize and create';
  closeButton.addEventListener('click', () => closeEditor());

  openButton.addEventListener('click', () => {
    openButton.disabled = true;
    void createInDrive(true).catch((error: unknown) => {
      openButton.disabled = false;
      status.set(formatError(error), 'error');
    });
  });

  void attemptSilentCreate();

  async function attemptSilentCreate(): Promise<void> {
    openButton.disabled = true;
    try {
      await createInDrive(false);
    } catch (error) {
      if (openButton.hidden) {
        status.set(formatError(error), 'error');
        return;
      }
      openButton.disabled = false;
      status.set('Click "Authorize and create" to continue.');
    }
  }

  async function createInDrive(interactive: boolean): Promise<void> {
    status.set('Requesting Microsoft authorization…');
    const token = await requestAccessToken({
      interactive,
      prompt: interactive ? 'select_account' : 'none',
    });
    openButton.hidden = true;

    status.set('Loading blank .elpx template…');
    const templateResponse = await fetch(BLANK_TEMPLATE_PATH);
    if (!templateResponse.ok) {
      throw new Error(`Blank template is missing at ${BLANK_TEMPLATE_PATH}.`);
    }
    const editorBytes = await templateResponse.arrayBuffer();

    status.set('Creating OneDrive file…');
    const parent: DriveItemRef = {
      itemId: createState.folderId ?? 'root',
      driveId: createState.driveId,
    };
    const filename = await pickUntitledFilename(token, parent);
    const created = await createDriveItem({
      token,
      parent,
      name: filename,
      bytes: editorBytes,
      mimeType: ELPX_MIME_TYPE,
      conflictBehavior: 'rename',
    });

    await openEditor(
      root,
      status,
      token,
      created,
      editorBytes,
      parent.driveId,
      true,
    );
  }
}

const DEFAULT_FILENAME = 'Untitled.elpx';
const NUMBERED_FILENAME_REGEX = /^Untitled \((\d+)\)\.elpx$/;

/**
 * Pick a non-colliding filename by listing existing items under the target
 * folder. Microsoft Graph's `$filter` does not support `startswith` over the
 * `name` field reliably for personal drives, so the matching happens locally
 * over a `name eq` shortlist.
 */
async function pickUntitledFilename(
  token: string,
  parent: DriveItemRef,
): Promise<string> {
  const existing = new Set<string>();
  try {
    const result = await listDriveChildren({
      token,
      parent,
      top: 200,
      select: ['name'],
    });
    for (const file of result.value) {
      if (typeof file.name === 'string') {
        existing.add(file.name);
      }
    }
    console.log('[onedrive-exelearning] Existing files in folder:', [
      ...existing,
    ]);
  } catch (error) {
    console.warn(
      '[onedrive-exelearning] Could not list existing files; using default name:',
      error,
    );
    return DEFAULT_FILENAME;
  }

  if (!existing.has(DEFAULT_FILENAME)) {
    return DEFAULT_FILENAME;
  }

  let highest = 0;
  for (const name of existing) {
    const match = NUMBERED_FILENAME_REGEX.exec(name);
    if (match) {
      const value = Number.parseInt(match[1], 10);
      if (Number.isFinite(value) && value > highest) {
        highest = value;
      }
    }
  }
  return `Untitled (${highest + 1}).elpx`;
}

function cleanCreateUrl(state: OneDriveCreateState): void {
  const url = new URL(window.location.href);
  url.search = '';
  if (state.folderId) {
    url.searchParams.set('folderId', state.folderId);
  }
  if (state.driveId) {
    url.searchParams.set('driveId', state.driveId);
  }
  if (state.userId) {
    url.searchParams.set('userId', state.userId);
  }
  window.history.replaceState(null, '', url.toString());
}
