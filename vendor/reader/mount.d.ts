import type { PackageEntries } from './package-reader.min.js';
export { type PackageEntries, readPackage, inspectPackage, readPackageResponse, ZipReadError } from './package-reader.min.js';
export function mount(frame: HTMLIFrameElement, input: { entries: PackageEntries; indexEntry: string; filename: string; bytes?: Blob | ArrayBuffer }): () => void;
