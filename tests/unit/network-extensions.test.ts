import { describe, expect, it } from 'vitest';
import type { ResolvedLine, ResolvedStation } from '../../src/data/types.js';
import { applyNetworkExtension } from '../../src/network/extensions.js';

function station(id: string): ResolvedStation {
  return { id, labels: [id], connections: [], icons: [], overrides: {} };
}

const line: ResolvedLine = {
  id: 'combined', system: 'Test', region: 'Test', name: 'Combined', years: '', color: '#112233',
  stations: [station('a'), station('b')], presentation: { width: 1400, labelRotation: -45 },
  network: {}, sourceFile: 'route.json', registryFile: 'stations.json', networkExtension: 'shared',
};

describe('network extensions', () => {
  it('does not change a line without an explicit extension reference', () => {
    const { networkExtension: _networkExtension, ...withoutReference } = line;
    expect(applyNetworkExtension(withoutReference, { system: 'Test', region: 'Test', network: {}, stations: {} }, {
      id: 'shared',
      presentation: { width: 900 },
    })).toEqual(withoutReference);
  });

  it('adds network context while line presentation remains authoritative', () => {
    const result = applyNetworkExtension(line, { system: 'Test', region: 'Test', network: {}, stations: {} }, {
      id: 'shared',
      services: {
        other: { label: 'Other', color: '#445566' },
        third: { label: 'Third', color: '#778899' },
      },
      interchanges: { a: ['other'] },
      sharedTrack: { mode: 'badges', services: ['other', 'third'], badgeStations: ['a'] },
      presentation: { width: 900, labelRotation: 0 },
    });
    expect(result.presentation.width).toBe(1400);
    expect(result.presentation.labelRotation).toBe(-45);
    expect(result.stations[0]?.connections).toEqual(['other', 'third']);
    expect(result.network.other?.label).toBe('Other');
  });

  it('rejects an extension connection that has no service definition', () => {
    expect(() => applyNetworkExtension(line, { system: 'Test', region: 'Test', network: {}, stations: {} }, {
      id: 'shared', interchanges: { a: ['missing'] },
    })).toThrow("unknown connection 'missing'");
  });

  it('preserves route station order and registry stations when geometry is present', () => {
    const withRegistry = {
      ...line,
      registryStations: [station('a'), station('b'), station('join')],
    };
    const result = applyNetworkExtension(withRegistry, { system: 'Test', region: 'Test', network: {}, stations: {} }, {
      id: 'shared', interchanges: { join: ['other'] },
    });
    expect(result.stations.map((item) => item.id)).toEqual(['a', 'b']);
    expect(result.registryStations?.map((item) => item.id)).toEqual(['a', 'b', 'join']);
  });
});
