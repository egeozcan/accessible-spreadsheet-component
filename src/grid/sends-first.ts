/**
 * The order in which a change is told: co-editors hear of it first (its
 * `operation` event), then the page, when all of it is made. A listener that
 * answers with a change of its own could otherwise send that before the one
 * it answers, and co-editors would make the two the other way round.
 */

/** A grid as this needs it. */
interface Telling {
  _toldLater: Event[] | null;
  dispatchEvent(event: Event): boolean;
}

/** For a method that changes what is stored and emits it: its other events are fired after it. */
export function sendsFirst(_target: object, _name: string, descriptor: PropertyDescriptor): void {
  const make = descriptor.value as (...args: unknown[]) => unknown;
  descriptor.value = function (this: Telling, ...args: unknown[]): unknown {
    if (this._toldLater) return make.apply(this, args);
    const events: Event[] = (this._toldLater = []);
    try {
      return make.apply(this, args);
    } finally {
      this._toldLater = null;
      for (const event of events) this.dispatchEvent(event);
    }
  };
}
