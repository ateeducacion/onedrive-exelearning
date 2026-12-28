export type PackageEntries = ReadonlyMap<string, Uint8Array | Blob>;
export class ZipReadError extends Error {
  readonly code: 'NOT_A_ZIP' | 'TOO_MANY_ENTRIES' | 'PACKAGE_TOO_LARGE' | 'UNSAFE_ENTRY' | 'CORRUPT';
}
/** Prefer a Blob: stored audio and video are then parts of it, not copies. */
export function readPackage(archive: Blob | ArrayBuffer, limits?: undefined, onlyPath?: string): Promise<{ entries: PackageEntries; totalUncompressedBytes: number }>;
export function inspectPackage(entries: PackageEntries, filename?: string): { indexEntry: string | null; legacy: boolean };
export function readPackageResponse(response: Response): Promise<Blob>;
export function fileResponse(file: Blob): Response;
export function mountPackage(frame: HTMLIFrameElement, input: { entries: PackageEntries; indexEntry: string; filename: string; bytes?: Blob | ArrayBuffer }, options: { child: string }): () => void;
