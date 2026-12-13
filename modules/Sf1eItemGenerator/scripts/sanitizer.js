/**
 * Starfinder 1e (sfrpg) — Item data conversion and sanitization.
 *
 * The shared item webhook returns PF2e-shaped items, so a Starfinder brief steers the content
 * and convertToSfrpg() reshapes the result into the sfrpg data model.
 */

const VALID_ITEM_TYPES = new Set([
  'weapon', 'equipment', 'shield', 'consumable', 'goods', 'technological',
  'magic', 'container', 'upgrade', 'fusion', 'weaponAccessory', 'ammunition',
]);

const TYPE_MAP = {
  weapon:     'weapon',
  armor:      'equipment',
  shield:     'shield',
  equipment:  'technological',
  consumable: 'consumable',
  treasure:   'goods',
  backpack:   'container',
  book:       'goods',
};

const SFRPG_BRIEF = '[Starfinder First Edition item for the sfrpg Foundry system. Science-fantasy setting '
  + '(the Pact Worlds and beyond): favour tech and Starfinder gear: laser pistols, plasma rifles, '
  + 'flechette guns, starknives, hardlight shields, powered armor, medipatches, serums, datapads, '
  + 'nanite and graviton gadgets, with Starfinder flavour and prices in credits. Item level is 1-20 and '
  + 'bulk is a number, "L" (light) or "-" (negligible).]\n\n';

/** Prefix the user's description with the Starfinder brief (once). */
export function starfinderBrief(description) {
  const d = String(description || '');
  return d.startsWith('[Starfinder First Edition') ? d : SFRPG_BRIEF + d;
}

function priceInCredits(price) {
  const v = price?.value ?? price;
  if (typeof v === 'number') return v;
  if (!v || typeof v !== 'object') return 0;
  return Math.round((v.pp || 0) * 1000 + (v.gp || 0) * 10 + (v.sp || 0) + (v.cp || 0) / 10);
}

function bulkOf(source) {
  const b = source.weight?.value ?? source.bulk?.value ?? source.bulk;
  if (b === undefined || b === null || b === '') return 'L';
  return String(b);
}

function damageParts(source) {
  const d = source.damage;
  if (!d) return [];
  if (Array.isArray(d.parts)) return d.parts;
  if (d.dice && d.die) {
    const types = d.damageType ? { [d.damageType]: true } : {};
    return [{ formula: `${d.dice}${d.die}`, types, operator: '' }];
  }
  return [];
}

/** Reshape a PF2e-style item into the sfrpg data model; leaves already-sfrpg items alone. */
export function convertToSfrpg(itemData, requestedType) {
  const src = itemData.system || {};
  const type = VALID_ITEM_TYPES.has(itemData.type)
    ? itemData.type
    : (TYPE_MAP[itemData.type] || TYPE_MAP[requestedType] || 'goods');

  const level = typeof src.level === 'object' ? src.level?.value : src.level;
  const system = {
    description: { value: src.description?.value || '', chat: '', unidentified: '' },
    level:       Math.max(0, Math.min(20, Number(level) || 0)),
    price:       priceInCredits(src.price),
    bulk:        bulkOf(src),
    quantity:    Number(src.quantity) || 1,
    source:      '',
    identified:  true,
  };

  if (type === 'weapon') {
    system.damage = { parts: damageParts(src) };
    system.range = { value: Number(src.range?.value ?? src.range) || null, units: 'ft' };
  }

  itemData.type   = type;
  itemData.system = system;
  delete itemData.effects;
  return itemData;
}

export function sanitizeItemDataSfrpg(itemData, requestedType) {
  if (!itemData._id || !/^[a-zA-Z0-9]{16}$/.test(itemData._id)) {
    itemData._id = foundry.utils.randomID(16);
  }

  convertToSfrpg(itemData, requestedType);

  if (!itemData.name) itemData.name = 'Unnamed Item';
  if (!itemData.img)  itemData.img  = 'icons/svg/item-bag.svg';
  else if (itemData.img.startsWith('systems/pf2e/')) itemData.img = 'icons/svg/item-bag.svg';

  return itemData;
}

export function tryFixItemValidationError(itemData, errorMessage) {
  const invalidTypeMatch = errorMessage.match(/"(\w+)" is not a valid type/);
  if (invalidTypeMatch && itemData.type === invalidTypeMatch[1]) {
    itemData.type = 'goods';
    return true;
  }
  return false;
}
