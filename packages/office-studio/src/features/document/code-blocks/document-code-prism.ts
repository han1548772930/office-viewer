import { DOCUMENT_CODE_PRISM_CONFIG } from './document-code-prism-config'
import Prism from 'prismjs'

// The core is CommonJS and bundlers may defer its execution until a value is
// read. Initialize it in a dependency module before language side effects run;
// those scripts read the global Prism instead of importing the core themselves.
Prism.manual = DOCUMENT_CODE_PRISM_CONFIG.manual
Prism.disableWorkerMessageHandler = DOCUMENT_CODE_PRISM_CONFIG.disableWorkerMessageHandler
Reflect.set(globalThis, 'Prism', Prism)

export default Prism
