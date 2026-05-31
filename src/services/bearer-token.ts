import { AsyncLocalStorage } from "node:async_hooks";

const tokenStore = new AsyncLocalStorage<string>();

export function getBearerToken(): string | undefined {
  return tokenStore.getStore();
}

export function runWithBearerToken<T>(token: string, fn: () => T): T {
  return tokenStore.run(token, fn);
}
