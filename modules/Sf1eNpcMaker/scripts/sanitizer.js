/**
 * Starfinder 1e (sfrpg) — NPC data conversion and sanitization.
 *
 * The shared NPC webhook returns PF2e-shaped actors, so a Starfinder brief steers the content
 * and convertToSfrpgNpc() reshapes the result into the sfrpg npc data model.
 */

const SFRPG_BRIEF = '[Starfinder First Edition NPC for the sfrpg Foundry system. Science-fantasy setting '
  + '(the Pact Worlds and beyond): use Starfinder races (android, kasatha, lashunta, shirren, vesk, ysoki, '
  + 'human...), tech weapons and armor (laser pistols, plasma rifles, flechette guns, starknives, '
  + 'hardlight shields), EAC and KAC instead of a single AC, Starfinder skills where they fit '
  + '(Computers, Piloting, Engineering), and Starfinder flavour for gear. The level is the creature\'s CR.]\n\n';

/** Prefix the user's description with the Starfinder brief (once). */
export function starfinderBrief(description) {
  const d = String(description || '');
  return d.startsWith('[Starfinder First Edition') ? d : SFRPG_BRIEF + d;
}

const ABILITIES = ['str', 'dex', 'con', 'int', 'wis', 'cha'];
const SAVES     = { fortitude: 'fort', reflex: 'reflex', will: 'will' };
const ID_RE     = /^[a-zA-Z0-9]{16}$/;

function damagePartsOf(item) {
  const rolls = Object.values(item.system?.damageRolls || {});
  return rolls.map(r => ({
    formula:  r.damage || '1d4',
    types:    r.damageType ? { [r.damageType]: true } : {},
    operator: '',
  }));
}

function convertItem(item) {
  const description = { value: item.system?.description?.value || '', chat: '', unidentified: '' };

  if (item.type === 'melee' || item.type === 'weapon') {
    const ranged = item.system?.weaponType?.value === 'ranged' || item.type === 'weapon';
    return {
      ...item,
      type: 'weapon',
      system: {
        description,
        actionType:  ranged ? 'rwak' : 'mwak',
        attackBonus: Number(item.system?.bonus?.value) || 0,
        damage:      { parts: damagePartsOf(item) },
        quantity:    1,
        equipped:    true,
        identified:  true,
      },
    };
  }

  if (item.type === 'action' || item.type === 'feat') {
    return {
      ...item,
      type: 'feat',
      system: {
        description,
        requirements: '',
        activation:   { type: item.system?.actions?.value ? 'action' : '', cost: Number(item.system?.actions?.value) || 0 },
      },
    };
  }

  return null;
}

/** Reshape a PF2e-style NPC into the sfrpg npc data model. */
export function convertToSfrpgNpc(actorData) {
  const src = actorData.system || {};

  const abilities = {};
  for (const key of ABILITIES) {
    const mod = Number(src.abilities?.[key]?.mod ?? src.abilities?.[key]?.value) || 0;
    abilities[key] = { value: 10 + mod * 2, mod };
  }

  const ac  = Number(src.attributes?.ac?.value) || 10;
  const hp  = Number(src.attributes?.hp?.max ?? src.attributes?.hp?.value) || 1;
  const cr  = Math.max(0, Number(src.details?.level?.value ?? src.details?.level) || 0);

  const savingThrows = {};
  for (const [from, to] of Object.entries(SAVES)) {
    savingThrows[to] = { bonus: Number(src.saves?.[from]?.value) || 0 };
  }

  const items = (actorData.items || []).map(convertItem).filter(Boolean);
  const biography = [src.details?.blurb, src.details?.publicNotes].filter(Boolean).join('<hr>');

  actorData.type = 'npc';
  actorData.system = {
    abilities,
    attributes: {
      hp:    { value: hp, max: hp },
      eac:   { value: ac - 1 },
      kac:   { value: ac },
      speed: { mainMovement: 'land', land: { value: Number(src.attributes?.speed?.value) || 30 } },
    },
    details: {
      cr,
      type:      'humanoid',
      biography: { value: biography },
    },
    savingThrows,
  };
  actorData.items = items;
  delete actorData.effects;
  return actorData;
}

export function sanitizeActorDataSfrpg(actorData) {
  const generateId = () => foundry.utils.randomID(16);

  if (!actorData._id || !ID_RE.test(actorData._id)) actorData._id = generateId();
  if (actorData._stats?.exportSource?.uuid) actorData._stats.exportSource.uuid = `Actor.${actorData._id}`;

  convertToSfrpgNpc(actorData);

  for (const item of actorData.items) {
    if (!item._id || !ID_RE.test(item._id)) item._id = generateId();
    if (!item.img || item.img.startsWith('systems/pf2e/')) {
      item.img = item.type === 'weapon' ? 'icons/svg/sword.svg' : 'icons/svg/aura.svg';
    }
  }

  if (!actorData.img || actorData.img.startsWith('systems/pf2e/')) actorData.img = 'icons/svg/mystery-man.svg';
  return actorData;
}

export function tryFixValidationError(actorData, errorMessage) {
  const invalidTypeMatch = errorMessage.match(/"(\w+)" is not a valid type/);
  if (!invalidTypeMatch) return false;

  const before = actorData.items.length;
  actorData.items = actorData.items.filter(i => i.type !== invalidTypeMatch[1]);
  return actorData.items.length < before;
}
