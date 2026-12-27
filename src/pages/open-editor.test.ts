import { afterEach, expect, it, vi } from 'vitest';
import { StaticEditorFrame } from '../../vendor/reader/EmbeddingClient.js';
import { publishElpxThumbnail } from '../onedrive/onedrive-thumbnail';
import { saveDriveFile } from '../onedrive/onedrive-upload';
import { StatusView } from '../ui/status';
import { openEditor } from './open-editor';

vi.mock('../onedrive/onedrive-upload', () => ({ saveDriveFile: vi.fn() }));
vi.mock('../onedrive/onedrive-thumbnail', () => ({
  publishElpxThumbnail: vi.fn(),
}));
vi.mock('../ui/dialogs', () => ({
  SavingModal: class {
    showSaving() {}
    hide() {}
  },
}));

afterEach(() => {
  vi.clearAllMocks();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

async function setup() {
  const button = Object.assign(new EventTarget(), { disabled: true });
  const title = { textContent: '' };
  const host = { replaceChildren: vi.fn() };
  const root = {
    querySelector(selector: string) {
      if (selector === '#save-drive') return button;
      return selector === '#editor-filename' ? title : host;
    },
  } as unknown as HTMLElement;
  const location = new URL('https://app.test/open/?itemId=original');
  const replaceState = vi.fn();
  const target = Object.assign(new EventTarget(), {
    location,
    history: { replaceState },
    setTimeout,
    clearTimeout,
  });
  vi.stubGlobal('window', target);
  function reply(type: string, data = {}) {
    target.dispatchEvent(
      Object.assign(new Event('message'), {
        origin: location.origin,
        source: peer,
        data: { type, ...data },
      }),
    );
  }
  const peer = {
    postMessage({ type, requestId }: { type: string; requestId: string }) {
      if (type === 'OPEN_FILE') reply('OPEN_FILE_SUCCESS', { requestId });
      if (type === 'REQUEST_SAVE')
        reply('SAVE_FILE', { requestId, bytes: new ArrayBuffer(4) });
      if (type === 'CONFIRM_SAVE') reply('STATE', { requestId, isDirty: true });
    },
  };
  vi.stubGlobal('document', {
    createElement: () => ({ contentWindow: peer, setAttribute: vi.fn() }),
  });
  vi.spyOn(StaticEditorFrame.prototype, 'load').mockImplementation(
    async function (this: StaticEditorFrame) {
      const ready = this.ready();
      reply('EXELEARNING_READY', { capabilities: ['CONFIRM_SAVE'] });
      await ready;
    },
  );
  const status = new StatusView({ dataset: {} } as HTMLElement);
  await openEditor(
    root,
    status,
    'token',
    { id: 'original', name: 'Course.elpx' },
    new ArrayBuffer(8),
    'old',
  );
  return { button, title, replaceState, reply };
}

it('blocks saving after the frame restarts, including keyboard saves', async () => {
  const { button, reply } = await setup();
  expect(button.disabled).toBe(false);
  reply('EXELEARNING_READY');
  expect(button.disabled).toBe(true);
  button.dispatchEvent(new Event('click'));
  expect(saveDriveFile).not.toHaveBeenCalled();
});

it('keeps new changes dirty and targets the copy for later saves and thumbnails', async () => {
  const { button, title, replaceState } = await setup();
  const copy = {
    id: 'copy',
    name: 'Copy.elpx',
    cTag: 'v1',
    parentReference: { driveId: 'new' },
  };
  vi.mocked(saveDriveFile).mockResolvedValue(copy);
  for (let count = 1; count <= 2; count++) {
    button.dispatchEvent(new Event('click'));
    button.dispatchEvent(new Event('click'));
    await vi.waitFor(() => expect(button.disabled).toBe(false));
    expect(saveDriveFile).toHaveBeenCalledTimes(count);
    expect(
      window.dispatchEvent(new Event('beforeunload', { cancelable: true })),
    ).toBe(false);
    expect(title.textContent).toBe(copy.name);
    const url = replaceState.mock.lastCall?.[2] as URL;
    expect(url.searchParams.get('itemId')).toBe('copy');
    expect(url.searchParams.get('driveId')).toBe('new');
    expect(vi.mocked(publishElpxThumbnail).mock.lastCall?.[0].ref).toEqual({
      itemId: 'copy',
      driveId: 'new',
    });
  }
  expect(vi.mocked(saveDriveFile).mock.lastCall?.[0].snapshot).toMatchObject({
    itemId: 'copy',
    driveId: 'new',
    name: 'Copy.elpx',
    cTag: 'v1',
  });
});
