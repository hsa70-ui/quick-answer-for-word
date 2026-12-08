// In-process request lifecycle events for /api/answer.
//   'start'   { requestId, subject }          subject = requested id or null
//   'success' { requestId, subject }
//   'failure' { requestId, subject, code, message }
// Also tracks the in-flight count and the most recent failure.
import { EventEmitter } from 'node:events';

export class Activity extends EventEmitter {
  constructor() {
    super();
    this.inFlight = 0;
    this.lastFailure = null;
  }

  start({ requestId, subject = null }) {
    this.inFlight += 1;
    this.emit('start', { requestId, subject });
  }

  success({ requestId, subject = null }) {
    this.inFlight = Math.max(0, this.inFlight - 1);
    this.emit('success', { requestId, subject });
  }

  failure({ requestId, subject = null, code, message }) {
    this.inFlight = Math.max(0, this.inFlight - 1);
    this.lastFailure = { at: new Date().toISOString(), code, message };
    this.emit('failure', { requestId, subject, code, message });
  }

  snapshot() {
    return { inFlight: this.inFlight, lastFailure: this.lastFailure };
  }
}

/** Shared singleton used by the server; tests may create their own. */
export const activity = new Activity();
