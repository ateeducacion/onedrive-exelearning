import { afterEach, expect, it, vi } from 'vitest';
import {
  createDriveItem,
  downloadDriveItem,
  putItemContent,
} from './onedrive-api';
import { publishElpxThumbnail } from './onedrive-thumbnail';

const options = { ref: { itemId: 'demo' }, token: 'graph-only' };
const item = { id: 'demo', name: 'Course.elpx' };
// Graph's simple upload accepts files up to 250 MB.
const limit = 250_000_000;

afterEach(() => {
  vi.unstubAllGlobals();
});

it('reads a direct content response and uploads up to 250 MB to Graph', async () => {
  const request = vi.fn(async (url: string, init: RequestInit) => {
    expect(url).toMatch(/\/content$/);
    expect(new Headers(init.headers).get('authorization')).toBe(
      'Bearer graph-only',
    );
    return init.method === 'GET' ? new Response('course') : Response.json(item);
  });
  vi.stubGlobal('fetch', request);
  const bytes = await downloadDriveItem(options);
  expect(await bytes.text()).toBe('course');
  expect(
    await putItemContent({ ...options, bytes: new ArrayBuffer(limit) }),
  ).toEqual(item);
  expect(request.mock.calls.map(([, init]) => init.method)).toEqual([
    'GET',
    'PUT',
  ]);
});

it('publishes only the thumbnail, with no metadata write on preview', async () => {
  const request = vi.fn(
    async (_url: string, _init: RequestInit) => new Response(),
  );
  vi.stubGlobal('fetch', request);
  const entries = new Map<string, Uint8Array>();
  await publishElpxThumbnail({ ...options, entries });
  expect(request).not.toHaveBeenCalled();
  entries.set('screenshot.png', new Uint8Array([1, 2]));
  await publishElpxThumbnail({ ...options, entries });
  expect(request).toHaveBeenCalledTimes(1);
  expect(request.mock.calls[0][0]).toMatch(
    /demo\/thumbnails\/0\/source\/content$/,
  );
  expect(request.mock.calls[0][1].method).toBe('PUT');
});

it('refuses files over 250 MB before sending anything', async () => {
  const request = vi.fn();
  vi.stubGlobal('fetch', request);
  const bytes = new ArrayBuffer(limit + 1);
  await expect(putItemContent({ ...options, bytes })).rejects.toThrow(/250 MB/);
  await expect(
    createDriveItem({
      token: options.token,
      parent: { itemId: 'root' },
      name: 'Course.elpx',
      bytes,
    }),
  ).rejects.toThrow(/250 MB/);
  expect(request).not.toHaveBeenCalled();
});
