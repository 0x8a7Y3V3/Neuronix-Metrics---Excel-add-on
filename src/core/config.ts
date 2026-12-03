/** Values compiled into the pane at build time. Never holds a key. */
export interface RuntimeConfig {
  apiOrigin: string;
  apiBasePath: string;
  authHeader: string;
  /** Word before the key, such as "Bearer"; empty to send the bare key. */
  authScheme: string;
  /** Turns on holdings analysis once Neuronix has an endpoint for it. */
  holdingsAnalysis: boolean;
}

declare const __NEURONIX_CONFIG__: RuntimeConfig;

export function buildConfig(): RuntimeConfig {
  return __NEURONIX_CONFIG__;
}
