/**
 * Imprime el catálogo de funciones del motor (nombre en español / inglés y firma),
 * para escribir lecciones: `npm run functions`.
 */
import { functionCatalog } from '../src/engine/evaluator/functions';

const defs = functionCatalog();
console.log(`${defs.length} funciones\n`);
for (const def of defs) console.log(`${def.es[0].padEnd(22)} ${def.en[0].padEnd(22)} ${def.sig}  —  ${def.help}`);
