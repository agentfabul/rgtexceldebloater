import { randomUUID } from 'node:crypto';

const UUID_V4 = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

/** Job ids are random v4 UUIDs: unguessable, and safe to use as folder names. */
export function newJobId(): string {
  return randomUUID();
}

export function isJobId(value: string): boolean {
  return UUID_V4.test(value);
}
