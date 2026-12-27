import './exe-external-media-host.min.js';
import child from './exe-external-media-child.min.js?raw';
import { mountPackage } from './package-reader.min.js';

export { readPackage, inspectPackage, readPackageResponse, ZipReadError } from './package-reader.min.js';

export function mount(frame, input) {
  return mountPackage(frame, input, { child });
}
