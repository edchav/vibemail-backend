/**
 * The files of the repository, for the tests that read them. Most rules show in what the engine
 * answers. A few do not, such as that nothing but the provider names a host of Microsoft, and
 * those are held by a look at the engine's text.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

/** The root of the repository. */
export const ROOT = join(__dirname, '..', '..');

/** Every file below a folder, as its path from the root with `/` between the parts. */
export function filesBelow(folder: string): string[] {
  return readdirSync(join(ROOT, folder), { withFileTypes: true }).flatMap((entry) =>
    entry.isDirectory() ? filesBelow(`${folder}/${entry.name}`) : [`${folder}/${entry.name}`],
  );
}

/**
 * Every file of the engine: the logic in `src/`, the function files in `api/`, and the programs of
 * the owner's machine in `scripts/` (8.5).
 */
export const engineFiles = (): string[] => ['src', 'api', 'scripts'].flatMap(filesBelow);

/** The text of a file, named by its path from the root. */
export const textOf = (file: string): string => readFileSync(join(ROOT, file), 'utf8');
