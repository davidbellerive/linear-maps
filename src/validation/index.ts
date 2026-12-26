import { ZodError, type ZodType } from 'zod';

export class DataValidationError extends Error {
  constructor(public readonly source: string, public readonly issues: readonly string[]) {
    super(`${source}: ${issues.join('; ')}`);
    this.name = 'DataValidationError';
  }
}

export function parseJson<T>(source: string, schema: ZodType<T>, filePath: string): T {
  let value: unknown;
  try {
    value = JSON.parse(source);
  } catch (error) {
    throw new DataValidationError(filePath, [`Invalid JSON: ${error instanceof Error ? error.message : String(error)}`]);
  }
  const result = schema.safeParse(value);
  if (!result.success) {
    throw new DataValidationError(filePath, result.error.issues.map((issue) => {
      const path = issue.path.length ? issue.path.join('.') : 'root';
      return `${path}: ${issue.message}`;
    }));
  }
  return result.data;
}

export function formatZodError(error: ZodError): string {
  return error.issues.map((issue) => `${issue.path.join('.') || 'root'}: ${issue.message}`).join('\n');
}

export * from './schemas.js';
