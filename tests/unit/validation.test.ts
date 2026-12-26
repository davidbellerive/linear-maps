import { describe, expect, it } from 'vitest';
import { lineSchema, stationRegistrySchema } from '../../src/validation/schemas.js';

const registry = {
  system: 'Test', region: 'Test', network: {},
  stations: { a: { label: 'Alpha' }, b: { label: 'Beta' } },
};

describe('schema validation', () => {
  it('accepts the current registry shape', () => {
    expect(stationRegistrySchema.safeParse(registry).success).toBe(true);
  });
  it('rejects invalid colours and duplicate station IDs', () => {
    expect(lineSchema.safeParse({ id: 'line', line_name: 'Line', color: 'red', stations: ['a', 'b'] }).success).toBe(false);
    expect(lineSchema.safeParse({ id: 'line', line_name: 'Line', color: '#112233', stations: ['a', 'a'] }).success).toBe(false);
  });
});
