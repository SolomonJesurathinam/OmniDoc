/* PDF.js's worker, with what an older WebView lacks put in first */
import "./pdf-old.mjs";
export { WorkerMessageHandler } from "./lib/pdf.worker.min.mjs";
