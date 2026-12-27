import { describe, expect, it } from 'vitest';
import path from 'node:path';
import { inspectProject, formatInspection } from '../../src/validation/inspect.js';

const root = path.resolve(__dirname, '../../samples/visual-review');

describe('visual review acceptance', () => {
  it('detects no route, label, marker, or canvas collisions in reviewed samples', async () => {
    const results = await inspectProject(root);
    expect(results).toHaveLength(10);
    const issues = results.flatMap((result) => result.issues.map((issue) => `${result.lineName}: ${issue.kind} ${issue.element} / ${issue.conflict}`));
    expect(issues, formatInspection(results)).toEqual([]);
  });
});
