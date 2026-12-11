/**
 * Roll20 has no Active Effects or rule elements, so the shared automation
 * engines run on the item and their output is written as the plain bonuses the
 * sheets understand: the 5e sheet's item modifiers, and a bonus line in PF2e notes.
 */
import { automateDnd5eItem, automatePf2eItem } from './vendor/automation.js';
import { titleCase, signed } from './util.js';

const ABILITY_NAMES = { str: 'Strength', dex: 'Dexterity', con: 'Constitution', int: 'Intelligence', wis: 'Wisdom', cha: 'Charisma' };
const SKILL_NAMES = { acr: 'Acrobatics', ani: 'Animal Handling', arc: 'Arcana', ath: 'Athletics', dec: 'Deception', his: 'History',
  ins: 'Insight', itm: 'Intimidation', inv: 'Investigation', med: 'Medicine', nat: 'Nature', prc: 'Perception', prf: 'Performance',
  per: 'Persuasion', rel: 'Religion', slt: 'Sleight of Hand', ste: 'Stealth', sur: 'Survival' };
const FIXED_KEYS = {
  'system.attributes.ac.bonus': 'AC', 'system.attributes.init.bonus': 'Initiative', 'system.bonuses.spell.dc': 'Spell DC',
  'system.bonuses.abilities.save': 'Saving Throws', 'system.bonuses.abilities.check': 'Ability Checks', 'system.bonuses.abilities.skill': 'Skill Checks',
  'system.bonuses.mwak.attack': 'Melee Attacks', 'system.bonuses.rwak.attack': 'Ranged Attacks',
  'system.bonuses.mwak.damage': 'Melee Damage', 'system.bonuses.rwak.damage': 'Ranged Damage',
  'system.bonuses.msak.attack': 'Spell Attack', 'system.bonuses.rsak.attack': 'Spell Attack',
};

function modifierLabel(key) {
  if (FIXED_KEYS[key]) return FIXED_KEYS[key];
  let m = key.match(/^system\.abilities\.(\w+)\.bonuses\.(save|check)$/);
  if (m && ABILITY_NAMES[m[1]]) return `${ABILITY_NAMES[m[1]]} ${titleCase(m[2] === 'save' ? 'save' : 'check')}`;
  m = key.match(/^system\.skills\.(\w+)\.bonuses\.check$/);
  if (m && SKILL_NAMES[m[1]]) return SKILL_NAMES[m[1]];
  return null;
}

export function dnd5eSheetModifiers(item) {
  const copy = structuredClone(item);
  automateDnd5eItem(copy);
  const totals = new Map();
  for (const effect of copy.effects || []) {
    if (effect.disabled || effect.flags?.cfer?.aura) continue;
    for (const change of effect.changes || []) {
      const label = modifierLabel(change.key);
      const value = Number(change.value);
      if (label && Number.isFinite(value) && value) totals.set(label, (totals.get(label) || 0) + value);
    }
  }
  return [...totals].map(([label, value]) => `${label} ${signed(value)}`);
}

export function pf2eSheetBonuses(item) {
  const copy = structuredClone(item);
  automatePf2eItem(copy);
  const out = [];
  for (const rule of copy.system?.rules || []) {
    if (rule.key !== 'FlatModifier' || rule.predicate?.length) continue;
    const value = Number(rule.value);
    if (!Number.isFinite(value) || !value) continue;
    const selectors = [].concat(rule.selector || []).map(s => titleCase(String(s).replace(/-/g, ' ')));
    out.push(`${signed(value)}${rule.type ? ` ${rule.type}` : ''} to ${selectors.join(', ')}`);
  }
  return [...new Set(out)];
}
