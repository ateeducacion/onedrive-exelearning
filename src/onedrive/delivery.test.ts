import { afterEach, expect, it, vi } from 'vitest';
import { downloadDriveItem } from './onedrive-api';
import { publishElpxThumbnail } from './onedrive-thumbnail';
import { uploadContent } from './onedrive-upload';

const options = { ref: { itemId: 'demo' }, token: 'graph-only' };
const item = { id: 'demo', name: 'Course.elpx' };
const limit = 4 * 1024 * 1024;

afterEach(() => {
  vi.unstubAllGlobals();
});

it('reads a direct content response and uploads up to 4 MiB to Graph', async () => {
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
    await uploadContent({ ...options, bytes: new ArrayBuffer(limit) }),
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

it.each([201, 401])(
  'keeps Graph credentials out of chunk requests (status %i)',
  async status => {
    const uploadUrl = 'https://storage.invalid/session';
    const bytes = new ArrayBuffer(limit + 1);
    let offset = 0;
    let chunks = 0;
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      const headers = new Headers(init.headers);
      if (init.method === 'POST') {
        expect(url).toMatch(/\/createUploadSession$/);
        expect(headers.get('authorization')).toBe('Bearer graph-only');
        return Response.json({ uploadUrl });
      }
      expect(init.method).toBe('PUT');
      expect(url).toBe(uploadUrl);
      expect(headers.has('authorization')).toBe(false);
      const end = offset + (init.body as ArrayBuffer).byteLength;
      expect(headers.get('content-range')).toBe(
        `bytes ${offset}-${end - 1}/${bytes.byteLength}`,
      );
      chunks++;
      if (status === 401)
        return Response.json(
          { error: { message: 'Session expired' } },
          { status },
        );
      offset = end;
      return Response.json(item, {
        status: offset === bytes.byteLength ? 201 : 202,
      });
    });
    const result = uploadContent({ ...options, bytes });
    if (status === 401) {
      await expect(result).rejects.toMatchObject({ status: 401 });
      expect(chunks).toBe(1);
    } else {
      await expect(result).resolves.toEqual(item);
      expect(offset).toBe(bytes.byteLength);
      expect(chunks).toBeGreaterThan(1);
    }
  },
);
