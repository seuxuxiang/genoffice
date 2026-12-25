/**
 * The desktop apps talk to a fully implemented `window.desktop`-style bridge.
 * In the browser most of that surface has no meaning (native dialogs, printing,
 * Zotero, ...). `createWebHost` lets an app declare the methods that *do* work
 * and answers everything else with a per-name safe default, so an editor boots
 * instead of throwing on the first missing native call.
 */

export type WebHostOverrides = Record<string, unknown>

export interface WebHostDefaults {
  /** value returned by `get<Name>()` */
  get?: unknown
  /** value returned by `is<Name>()` / `has<Name>()` */
  flag?: boolean
  /** value returned by any other method */
  call?: unknown
}

export interface CreateWebHostOptions {
  /**
   * Exact return values for methods the defaults cannot guess, keyed by method
   * name (`{ getRecentFiles: [] }`). Missing methods still get a fallback.
   */
  values?: Record<string, unknown>
  /** Values for methods matched by prefix, e.g. `{ get: { getTheme: 'system' } }`. */
  defaults?: WebHostDefaults
}

function fallbackFor(prop: string, defaults: WebHostDefaults): unknown {
  const values = defaults.get as Record<string, unknown> | undefined
  if (/^on[A-Z]/.test(prop)) return () => () => {}
  if (/^(get|list|read)[A-Z]/.test(prop)) {
    return async () => values?.[prop] ?? null
  }
  if (/^(is|has|can)[A-Z]/.test(prop)) {
    // synchronous on purpose: editors read these inside render and in `if`s
    return () => defaults.flag ?? false
  }
  if (/^(set|arm|report|signal|send|claim|ack|mark)[A-Z]?/.test(prop)) {
    return async () => undefined
  }
  return async () => defaults.call ?? undefined
}

/**
 * Wrap the real overrides in a Proxy that never returns `undefined` for a
 * method the renderer expects to exist. Property reads are cached so identity
 * comparisons (`api.onSaveRequested === ...`) stay stable across renders.
 */
export function createWebHost<T extends object>(
  overrides: WebHostOverrides,
  options: CreateWebHostOptions = {},
): T {
  const target = overrides as Record<string, unknown>
  const defaults = options.defaults ?? {}
  const values = options.values ?? {}
  const cache = new Map<string, unknown>()

  return new Proxy(target, {
    get(t, prop, receiver) {
      if (typeof prop !== 'string') return Reflect.get(t, prop, receiver)
      if (prop === 'then') return undefined
      if (Object.prototype.hasOwnProperty.call(t, prop)) return Reflect.get(t, prop, receiver)
      if (Object.prototype.hasOwnProperty.call(values, prop)) {
        const value = values[prop]
        return typeof value === 'function' ? value : async () => value
      }
      if (!cache.has(prop)) cache.set(prop, fallbackFor(prop, defaults))
      return cache.get(prop)
    },
    has() {
      return true
    },
  }) as T
}

/**
 * Publish a host on `window` under the name the renderer reads
 * (`window.desktop`, `window.sheetsApi`, ...). Returns the same object.
 */
export function installWebHost<T extends object>(name: string, host: T): T {
  ;(globalThis as unknown as Record<string, unknown>)[name] = host
  return host
}
