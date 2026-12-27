import type { PackageEntries } from '../../vendor/reader/mount.js';
import { readPackage } from '../../vendor/reader/package-reader.min.js';
import { type DriveItemRef, uploadThumbnail } from './onedrive-api';

const SCREENSHOT_PATH = 'screenshot.png';

/** Reuse the viewer's entries or read only the thumbnail after a save. */
export async function publishElpxThumbnail(
  options: { token: string; ref: DriveItemRef } & (
    | { bytes: ArrayBuffer }
    | { entries: PackageEntries }
  ),
): Promise<void> {
  try {
    const { entries } =
      'entries' in options
        ? options
        : await readPackage(options.bytes, undefined, SCREENSHOT_PATH);
    const screenshot = entries.get(SCREENSHOT_PATH);
    if (!screenshot) return;
    await uploadThumbnail({
      token: options.token,
      ref: options.ref,
      bytes: screenshot,
      mimeType: 'image/png',
    });
  } catch (error) {
    // Custom thumbnails are optional. A failed thumbnail must not retry a save.
    console.warn(
      '[onedrive-exelearning] Failed to publish OneDrive thumbnail:',
      error,
    );
  }
}
