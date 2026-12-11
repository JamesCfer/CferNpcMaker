// In the repo this re-exports the shared automation engines; the extension build
// replaces it with exports from a copy of shared/scripts/core/automation/.
export { automateDnd5eItem } from '../../../shared/scripts/core/automation/dnd5e-effects.js';
export { automatePf2eItem } from '../../../shared/scripts/core/automation/pf2e-rules.js';
