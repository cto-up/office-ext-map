import type { OfficeApp } from "office-ext-sdk";
import { ref, shallowRef } from "vue";
import { lay, netOf, type Net } from "./graph";
import type { Words } from "./i18n";

/** How the team's pages link, read when it is first looked at: Office lets a
 * page ask 30 times an hour. */
export function useNet(app: OfficeApp, w: Words) {
  const net = shallowRef<Net | null>(null);
  const truncated = ref(false);
  const reading = ref(false);
  const failed = ref("");
  async function read() {
    if (reading.value) return;
    reading.value = true;
    failed.value = "";
    try {
      const graph = await app.pageGraph();
      const next = netOf(graph);
      await lay(next);
      truncated.value = graph.truncated;
      net.value = next;
    } catch (e) {
      failed.value = (e as Error).message || w.notRead;
    }
    reading.value = false;
  }
  return { net, truncated, reading, failed, read };
}
export type NetStore = ReturnType<typeof useNet>;
