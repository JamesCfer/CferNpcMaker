/**
 * SF2e Item SystemAdapter — Starfinder 2e items. SF2e shares the PF2e engine and data model, so
 * this reuses the PF2e item pipeline with a Starfinder brief and remaps system paths.
 *
 * Output lands directly in the world's Items directory (game.items).
 *
 * @typedef {object} Sf2eItemFormData
 * @property {string} name        Item name.
 * @property {number} level       Item level (0–20).
 * @property {string} itemType    One of the ITEM_TYPE_LABELS keys.
 * @property {string} description Free-text description for the AI.
 */

import { SystemAdapter, postToN8n, ActorCreationError } from './core/adapter.js';
import { injectSheetImageButton }     from './core/sheet-image-button.js';
import { N8N_BASE, devUrl }          from './core/n8n.js';
import { detectModuleFolder }        from './core/utils.js';
import { sanitizeItemDataPf2e,
         tryFixItemValidationError,
         starfinderBrief,
         remapToSf2e }               from './sanitizer.js';
import { automateDocumentData }   from './core/automation/effects-foundry.js';

const MODULE_FOLDER = detectModuleFolder('Sf2eItemGenerator');
const ITEM_ENDPOINT = `${N8N_BASE}/webhook/pf2e-item-builder`;

const ITEM_TYPE_LABELS = {
  weapon:     'Weapon',
  armor:      'Armor',
  shield:     'Shield',
  equipment:  'Equipment',
  consumable: 'Consumable',
  treasure:   'Treasure',
  backpack:   'Container',
  book:       'Book',
};

export class Sf2eItemAdapter extends SystemAdapter {
  get moduleFolder() { return MODULE_FOLDER; }

  get module() {
    return {
      id:           'Sf2eItemGenerator',
      label:        'Starfinder 2e Item',
      icon:         'fa-solid fa-rocket',
      githubUrl:    'https://github.com/JamesCfer/Sf2eItemGenerator',
      historyLabel: 'Created Items',
    };
  }

  get systemId() { return 'sf2e'; }

  get supportsImageGeneration() { return true; }

  get formConfig() { return { documentNoun: 'item' }; }

  /* ── Form handling ──────────────────────────────────────── */

  /** @returns {Sf2eItemFormData} */
  gatherFormData(form) {
    const fd = new FormData(form);
    const name        = (fd.get('name')?.toString()?.trim()) || 'Generated Item';
    const level       = Number(fd.get('level')) || 0;
    const itemType    = (fd.get('itemType')?.toString() || 'equipment').trim();
    const description = (fd.get('description')?.toString()?.trim()) || '';

    if (!description) throw new Error('Please provide a description for the item.');
    return { name, level, itemType, description };
  }

  historyEntryFromForm(formData) {
    return {
      name:        formData.name,
      level:       formData.level,
      itemType:    formData.itemType,
      description: formData.description,
    };
  }

  historyMeta(entry) {
    const typeLabel = ITEM_TYPE_LABELS[entry.itemType] || 'Item';
    return `Lv.&nbsp;${entry.level}&nbsp;·&nbsp;${typeLabel}`;
  }

  populateForm(form, entry) {
    const nameInput    = form.querySelector('[name="name"]');
    const levelInput   = form.querySelector('[name="level"]');
    const typeSelect   = form.querySelector('[name="itemType"]');
    const descTextarea = form.querySelector('[name="description"]');
    if (nameInput)    nameInput.value    = entry.name ?? '';
    if (levelInput)   levelInput.value   = entry.level ?? 0;
    if (typeSelect)   typeSelect.value   = entry.itemType ?? 'equipment';
    if (descTextarea) descTextarea.value = entry.description ?? '';
  }

  /* ── Generation ─────────────────────────────────────────── */

  /**
   * @param {import('./core/adapter.js').GenerateOptions & { formData: Sf2eItemFormData }} opts
   * @returns {Promise<import('./core/adapter.js').AdapterResult>}
   */
  quickEditFields(document) {
    return [
      { key: 'name',               label: 'Name',  value: document.name,                        type: 'text' },
      { key: 'system.level.value', label: 'Level', value: document.system?.level?.value ?? 0,   type: 'number', min: 0, max: 25, step: 1 },
    ];
  }

  /* ── Sheet injection ────────────────────────────────────── */

  registerSheetHooks(getApp) {
    const inject = (app, html) => {
      if (!game.user?.isGM) return;
      const item = app.item || app.document;
      if (!item) return;

      const root = html instanceof HTMLElement ? html : html?.[0];
      if (!root) return;
      injectSheetImageButton({
        root,
        doc:     item,
        title:   'Generate an AI icon for this item (costs 4 NPC uses)',
        onClick: () => getApp()._generateImage(null, item.toObject(), 'sf2e'),
      });
    };

    Hooks.on('renderItemSheetPF2e', inject);
    Hooks.on('renderItemSheet', (app, html) => {
      if (game.system?.id !== 'sf2e') return;
      inject(app, html);
    });
  }

  async generate({ formData, key, devMode }) {
    const endpoint = devUrl(ITEM_ENDPOINT, devMode);
    const payload  = {
      name:        formData.name,
      level:       formData.level,
      itemType:    formData.itemType,
      description: starfinderBrief(formData.description),
      gameSystem:  'sf2e',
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

    const itemData = data.foundryItem || data.item || data;
    if (!itemData || typeof itemData !== 'object') throw new Error('No valid item data returned from server');

    sanitizeItemDataPf2e(itemData, formData.itemType);
    remapToSf2e(itemData);
    await automateDocumentData(itemData, { kind: 'item' });

    let item, attempts = 0;
    const maxAttempts = 30;
    while (!item && attempts < maxAttempts) {
      attempts++;
      try {
        item = await Item.create(itemData);
      } catch (error) {
        const errorText = error.toString ? error.toString() : String(error.message || error);
        if (tryFixItemValidationError(itemData, errorText)) continue;
        throw new ActorCreationError(`Foundry rejected the item: ${error.message}`, itemData);
      }
    }
    if (!item) throw new ActorCreationError('Item creation returned null after maximum retries', itemData);

    return {
      document:   item,
      exportData: {
        content:  JSON.stringify(itemData, null, 2),
        filename: `${item.name || 'item'}.json`,
        mimeType: 'application/json',
      },
      message: `Item "${item.name}" created successfully!`,
    };
  }
}
