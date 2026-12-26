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
  it('normalizes label rows, icons, and network defaults', () => {
    const parsed = stationRegistrySchema.parse({
      system: 'Test', region: 'Test',
      network: { other: { label: 'Other', color: '#112233' } },
      stations: { a: { label: 'Alpha', labels: ['Alpha', 'Alpha bis'], icons: ['bus', { key: 'airport', scale: 1.5 }] } },
    });
    expect(parsed.network.other?.label).toBe('Other');
    expect(parsed.stations.a?.icons).toEqual([{ key: 'bus', scale: 1 }, { key: 'airport', scale: 1.5 }]);
  });

  it('rejects inconsistent labels, raw newlines, and invalid icons', () => {
    expect(stationRegistrySchema.safeParse({ ...registry, stations: { a: { label: 'Alpha', labels: ['Beta'] } } }).success).toBe(false);
    expect(stationRegistrySchema.safeParse({ ...registry, stations: { a: { label: 'Alpha\nBeta' } } }).success).toBe(false);
    expect(stationRegistrySchema.safeParse({ ...registry, stations: { a: { label: 'Alpha', icons: [{ key: 'bus', scale: 0 }] } } }).success).toBe(false);
  });

  it('rejects invalid colours and duplicate station IDs', () => {
    expect(lineSchema.safeParse({ id: 'line', line_name: 'Line', color: 'red', stations: ['a', 'b'] }).success).toBe(false);
    expect(lineSchema.safeParse({ id: 'line', line_name: 'Line', color: '#112233', stations: ['a', 'a'] }).success).toBe(false);
  });
});
