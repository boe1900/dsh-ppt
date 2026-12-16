import { buildSessionHeader, checkSessionLog } from '@deepseek-ai/dsh-session';
import { ArraySessionData } from '@deepseek-ai/dsh-session-data';
import { Session } from '@deepseek-ai/dsh-session-store';

/** DSH 0.3 sessionProjections stub required by SystemPrompt initialization. */
export function provideSessionProjections(ctx) {
  const state = () => ({ sections: [], complete: false, needsRebuild: false });
  ctx.provide('sessionProjections', {
    register: async () => ({
      stateOf: state,
      readerFor: () => state,
      dispose: async () => {},
    }),
  });
}

/**
 * Build a detached DSH 0.3 Session from an optional seed log and header,
 * matching the removed `Session.create(id, seed, header)` helper.
 */
export function createSession(id, seed, header) {
  const resolved = header ?? buildSessionHeader(id, {
    createdAt: Date.now(), isSeeded: false,
  });
  const log = checkSessionLog(id, resolved, seed, undefined, 'snapshot');
  const data = new ArraySessionData(log, undefined);
  return Session.fromData(data, { mode: seed === undefined ? 'create' : 'restore' });
}
