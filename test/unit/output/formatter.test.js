import { describe, it, expect } from 'vitest';
import { formatOutput } from '../../../src/node/output/formatter.js';

describe('Output Formatter', () => {
  it('should format JSON output to stdout', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    const data = { id: '123', name: 'Test' };
    formatOutput(data, { json: true });

    console.log = originalLog;

    const output = JSON.parse(logs[0]);
    expect(output.id).toBe('123');
    expect(output.name).toBe('Test');
  });

  it('should handle null data in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput(null, { json: true });

    console.log = originalLog;
    expect(logs[0]).toBe('null');
  });

  it('should handle empty arrays in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput([], { json: true });

    console.log = originalLog;
    expect(JSON.parse(logs[0])).toEqual([]);
  });
});
