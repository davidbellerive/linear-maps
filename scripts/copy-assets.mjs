import { copyFile, mkdir } from 'node:fs/promises';
import path from 'node:path';

const root = process.cwd();
const source = path.join(root, 'assets', 'fonts');
const destination = path.join(root, 'dist', 'assets', 'fonts');
await mkdir(destination, { recursive: true });
for (const filename of ['LiberationSans-Regular.ttf', 'LiberationSans-Bold.ttf', 'Liberation-LICENSE.txt']) {
  await copyFile(path.join(source, filename), path.join(destination, filename));
}
console.log('Copied bundled fonts and license to dist/assets/fonts.');
