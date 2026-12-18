/**
 * SF1e NPC SystemAdapter — Starfinder 1e (sfrpg) NPCs. Reuses the shared NPC webhook with a
 * Starfinder brief and converts the PF2e-shaped result into the sfrpg npc data model.
 *
 * @typedef {object} Sf1eNpcFormData
 * @property {string}  name          NPC name.
 * @property {number}  level         Challenge rating (0–25).
 * @property {string}  description   Free-text description for the AI.
 */

import { SystemAdapter, postToN8n, ActorCreationError } from './core/adapter.js';
import { injectSheetImageButton }     from './core/sheet-image-button.js';
import { N8N_BASE, devUrl }          from './core/n8n.js';
import { detectModuleFolder }        from './core/utils.js';
import { sanitizeActorDataSfrpg,
         tryFixValidationError,
         starfinderBrief }           from './sanitizer.js';

const MODULE_FOLDER = detectModuleFolder('Sf1eNpcMaker');
const NPC_ENDPOINT  = `${N8N_BASE}/webhook/npc-builder`;

export class Sf1eNpcAdapter extends SystemAdapter {
  get moduleFolder() { return MODULE_FOLDER; }

  get module() {
    return {
      id:           'Sf1eNpcMaker',
      label:        'Starfinder 1e',
      icon:         'fa-solid fa-user-astronaut',
      githubUrl:    'https://github.com/JamesCfer/Sf1eNpcMaker',
      historyLabel: 'Created NPCs',
    };
  }

  get systemId() { return 'sfrpg'; }

  get supportsImageGeneration() { return true; }

  get formConfig() { return { documentNoun: 'NPC' }; }

  get progressSteps() { return ['Sending request…', 'Converting to Starfinder 1e…', 'Creating actor…']; }

  /* ── Form handling ──────────────────────────────────────── */

  /** @returns {Sf1eNpcFormData} */
  gatherFormData(form) {
    const fd = new FormData(form);
    const name          = (fd.get('name')?.toString()?.trim()) || 'Generated NPC';
    const level         = Number(fd.get('level')) || 1;
    const description   = (fd.get('description')?.toString()?.trim()) || '';

    if (!description) throw new Error('Please provide a description for the NPC.');
    return { name, level, description };
  }

  historyEntryFromForm(formData) {
    return {
      name:          formData.name,
      level:         formData.level,
      description:   formData.description,
    };
  }

  historyMeta(entry) { return `CR&nbsp;${entry.level}`; }

  populateForm(form, entry) {
    const nameInput      = form.querySelector('[name="name"]');
    const levelInput     = form.querySelector('[name="level"]');
    const descTextarea   = form.querySelector('[name="description"]');
    if (nameInput)      nameInput.value        = entry.name ?? '';
    if (levelInput)     levelInput.value       = entry.level ?? 1;
    if (descTextarea)   descTextarea.value     = entry.description ?? '';
  }

  /* ── Generation ─────────────────────────────────────────── */

  /**
   * @param {import('./core/adapter.js').GenerateOptions & { formData: Sf1eNpcFormData }} opts
   * @returns {Promise<import('./core/adapter.js').AdapterResult>}
   */
  quickEditFields(document) {
    return [
      { key: 'name',                        label: 'Name',  value: document.name,                                      type: 'text' },
      { key: 'system.details.cr',           label: 'CR',    value: document.system?.details?.cr ?? 0,                  type: 'number', min: 0, max: 25, step: 1 },
    ];
  }

  async generate({ formData, key, devMode, builderApp }) {
    const endpoint = devUrl(NPC_ENDPOINT, devMode);
    const payload  = {
      name:        formData.name,
      level:       formData.level,
      description: starfinderBrief(formData.description),
      gameSystem:  'sfrpg',
    };

    const { response, responseText } = await postToN8n(endpoint, payload, key);

    let data;
    try {
      data = JSON.parse(responseText);
    } catch (err) {
      throw new Error(`Invalid JSON response (${responseText.length} bytes): ${err.message}`);
    }

    if (!response.ok) throw new Error(data?.message || `Server returned status ${response.status}`);
    if (data?.ok === false) throw new Error(data?.message || data?.error || 'Server rejected the request');

    const actorData = data.foundryNpc || data.npcDesign || data.actor || data;
    if (!actorData || typeof actorData !== 'object') throw new Error('No valid actor data returned from server');
    if (!actorData.name || !actorData.type) {
      throw new Error(`Invalid actor data: missing ${!actorData.name ? 'name' : 'type'}`);
    }

    sanitizeActorDataSfrpg(actorData);

    let actor, attempts = 0;
    const maxAttempts = 30;
    while (!actor && attempts < maxAttempts) {
      attempts++;
      try {
        actor = await Actor.create(actorData);
      } catch (error) {
        const errorText = error.toString ? error.toString() : String(error.message || error);
        if (tryFixValidationError(actorData, errorText)) continue;
        throw new ActorCreationError(`Foundry rejected the actor: ${error.message}`, actorData);
      }
    }
    if (!actor) throw new ActorCreationError('Actor creation returned null after maximum retries', actorData);

    return {
      document:   actor,
      exportData: {
        content:  JSON.stringify(actorData, null, 2),
        filename: `${actor.name || 'npc'}.json`,
        mimeType: 'application/json',
      },
      message: `NPC "${actor.name}" created successfully!`,
    };
  }

  /* ── Sheet injection ────────────────────────────────────── */

  registerSheetHooks(getApp) {
    const inject = (app, html) => {
      if (!game.user?.isGM) return;
      const actor = app.actor || app.document;
      if (!actor || actor.type !== 'npc') return;

      const root = html instanceof HTMLElement ? html : html?.[0];
      if (!root) return;
      injectSheetImageButton({
        root,
        doc:     actor,
        title:   'Generate an AI image for this NPC (costs 4 NPC uses)',
        onClick: () => getApp()._generateImage(null, actor.toObject(), 'sfrpg'),
      });
    };

    Hooks.on('renderActorSheet', (app, html) => {
      if (game.system?.id !== 'sfrpg') return;
      if (app.actor?.type === 'npc') inject(app, html);
    });
  }
}
