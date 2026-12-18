/**
 * Trusted worker entry for Office Studio.
 * Runs legacy Office conversion in a separate Node.js process on the Orca host.
 */

import { createLegacyService } from "./legacy-convert.mjs";

export default function activate(orca) {
  const service = createLegacyService((message) => {
    try {
      orca.log?.(message);
    } catch {
      // logging must never break conversion
    }
  });
  orca.panels.handle("legacy.convert", async (input, context) => {
    return await service.convertRequest(input, context);
  });
  orca.panels.handle("legacy.begin", async (input) => service.beginRequest(input));
  orca.panels.handle("legacy.chunk", async (input) => service.chunkRequest(input));
  orca.panels.handle("legacy.finish", async (input) => await service.finishRequest(input));
  orca.panels.handle("legacy.read", async (input) => service.readRequest(input));
  orca.panels.handle("legacy.abort", async (input) => service.abortRequest(input));
}
