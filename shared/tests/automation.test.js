import { describe, it, expect } from 'vitest';
import { automatePf2eItem, automatePf2eActor, parseTarget, validateRules } from '../scripts/core/automation/pf2e-rules.js';
import { auraApplies } from '../scripts/core/native-auras.js';
import { automateDnd5eItem } from '../scripts/core/automation/dnd5e-effects.js';
import { materializePendingEffects, stripPending } from '../scripts/core/automation/effects-foundry.js';
import { plainText, parseDuration } from '../scripts/core/automation/text.js';

const pf = (type, name, html, extra = {}) => ({ type, name, system: { description: { value: html }, ...extra } });
const keys = (item) => item.system.rules.map(r => r.key);

describe('text helpers', () => {
  it('flattens inline links', () => {
    expect(plainText('<p>@Check[reflex|dc:20|basic] or take @Damage[2d6[fire]].</p>')).toBe('DC 20 reflex or take 2d6 fire damage.');
  });
  it('reads durations', () => {
    expect(parseDuration('for 1 minute')).toEqual({ value: 1, unit: 'minutes', expiry: 'turn-start' });
    expect(parseDuration("until the start of the warchief's next turn").expiry).toBe('turn-start');
    expect(parseDuration('until the end of your next turn').expiry).toBe('turn-end');
  });
});

describe('pf2e targets', () => {
  it('maps skills, saves and actions', () => {
    expect(parseTarget('Athletics checks to Grapple')).toEqual({ selectors: ['athletics'], predicate: ['action:grapple'] });
    expect(parseTarget('AC and saving throws').selectors).toEqual(['ac', 'saving-throw']);
    expect(parseTarget('Will saves against fear effects').predicate[0].or).toContain('item:trait:fear');
    expect(parseTarget('skill checks').selectors).toEqual(['skill-check']);
    expect(parseTarget('melee attack rolls').selectors).toEqual(['melee-attack-roll']);
    expect(parseTarget('Computers checks').selectors).toEqual(['computers']);
  });
});

describe('pf2e items', () => {
  it('turns an ally bonus within 15 feet into an Aura with a pending effect', () => {
    const item = pf('equipment', 'Banner of Unity', '<p>While you hold this banner, allies within 15 feet gain a +2 item bonus to skill checks.</p>');
    const r = automatePf2eItem(item);
    const aura = item.system.rules.find(x => x.key === 'Aura');
    expect(aura.radius).toBe(15);
    expect(aura.effects[0].affects).toBe('allies');
    expect(r.pending[0].rules).toEqual([{ key: 'FlatModifier', selector: 'skill-check', type: 'item', value: 2 }]);
  });

  it('keeps constant bonuses and resistances on the item and links activations as effects', () => {
    const item = pf('equipment', 'Cloak of Shadows', '<p>You gain a +1 item bonus to Stealth checks and Deception checks to Feint. You have resistance 5 to cold and fire.</p><p><strong>Activate</strong> [one-action]; <strong>Effect</strong> You gain a +2 status bonus to AC for 1 minute and a 20-foot fly Speed.</p>');
    const r = automatePf2eItem(item);
    expect(item.system.rules).toContainEqual({ key: 'FlatModifier', selector: 'stealth', type: 'item', value: 1 });
    expect(item.system.rules).toContainEqual({ key: 'FlatModifier', selector: 'deception', type: 'item', value: 1, predicate: ['action:feint'] });
    expect(item.system.rules.filter(x => x.key === 'Resistance').map(x => x.type)).toEqual(['cold', 'fire']);
    expect(r.pending[0].rules.map(x => x.key)).toEqual(['FlatModifier', 'BaseSpeed']);
    expect(r.pending[0].duration.unit).toBe('minutes');
    expect(item.system.description.value).toMatch(/@UUID\[__cfer:/);
  });

  it('adds weapon damage riders including crit persistent damage', () => {
    const item = pf('weapon', 'Flamebrand', '<p>This sword deals an extra 1d6 fire damage. On a critical hit, the target takes 1d10 persistent fire damage.</p>');
    automatePf2eItem(item);
    expect(item.system.rules).toEqual([
      { key: 'DamageDice', diceNumber: 1, dieSize: 'd6', damageType: 'fire', selector: '{item|_id}-damage' },
      { key: 'DamageDice', selector: '{item|_id}-damage', diceNumber: 1, dieSize: 'd10', critical: true, category: 'persistent', damageType: 'fire' },
    ]);
  });

  it('validates AI rules and converts inline aura payloads', () => {
    const ctx = { warnings: [], itemName: 'Test', addPending: () => 'p1' };
    const rules = validateRules([
      { key: 'FlatModifier', selector: 'ac', type: 'Item', value: '1' },
      { key: 'Bogus' },
      { key: 'Resistance', type: 'negative', value: 5 },
      { key: 'Aura', radius: 30, effects: [{ affects: 'allies', rules: [{ key: 'FlatModifier', selector: 'will', type: 'status', value: 1 }] }] },
    ], ctx);
    expect(rules[0]).toEqual({ key: 'FlatModifier', selector: 'ac', type: 'item', value: 1 });
    expect(rules[1]).toEqual({ key: 'Resistance', type: 'void', value: 5 });
    expect(rules[2].effects[0].uuid).toBe('__cfer:p1');
    expect(ctx.warnings).toContain('Dropped unknown rule key "Bogus"');
  });

  it('does not duplicate bonuses the AI already wrote', () => {
    const item = pf('equipment', 'Ring', '<p>You gain a +1 item bonus to Stealth checks.</p>', { rules: [{ key: 'FlatModifier', selector: 'stealth', type: 'item', value: 1 }] });
    automatePf2eItem(item);
    expect(item.system.rules).toHaveLength(1);
  });
});

describe('pf2e NPC abilities', () => {
  const action = (name, html, actionType = 'passive', extra = {}) => pf('action', name, html, { actionType: { value: actionType }, actions: { value: actionType === 'action' ? 1 : null }, ...extra });

  it('makes Sneak Attack work against off-guard targets', () => {
    const a = action('Sneak Attack', '<p>The rogue deals an extra 2d6 precision damage to off-guard creatures.</p>');
    automatePf2eItem(a, { onActor: true });
    expect(a.system.rules[0]).toEqual({ key: 'DamageDice', selector: 'strike-damage', category: 'precision', diceNumber: 2, dieSize: 'd6', predicate: ['target:condition:off-guard'] });
    expect(a.system.rules[1].toggleable).toBe('totm');
  });

  it('puts conditional passives behind a toggle', () => {
    const a = action('Pack Attack', "<p>The wolf deals an extra 1d4 damage to any creature within reach of at least two of the wolf's allies.</p>");
    automatePf2eItem(a, { onActor: true });
    expect(keys(a)).toEqual(['RollOption', 'DamageDice']);
    expect(a.system.rules[1].predicate).toEqual(['pack-attack']);
  });

  it('gives activated ally buffs a self effect that carries the aura', () => {
    const a = action('Inspiring Roar', '<p>Allies within 30 feet gain a +1 status bonus to attack rolls until the start of the warchief\'s next turn.</p>', 'action', { traits: { value: ['auditory', 'emotion'] } });
    const r = automatePf2eItem(a, { onActor: true });
    expect(a.system.selfEffect.uuid).toMatch(/^__cfer:/);
    const outer = r.pending.find(p => p.rules[0].key === 'Aura');
    expect(outer.rules[0].radius).toBe(30);
    expect(outer.duration.expiry).toBe('turn-start');
  });

  it('links target debuffs as an effect to apply', () => {
    const a = action('Hex of Weakness', '<p>The target takes a -2 status penalty to Fortitude saves for 1 minute.</p>', 'action');
    const r = automatePf2eItem(a, { onActor: true });
    expect(r.pending[0].name).toBe('Effect: Hex of Weakness (Target)');
    expect(r.pending[0].rules[0].value).toBe(-2);
  });

  it('handles glossary names and bare auras', () => {
    const actor = { system: { details: { level: { value: 5 } } }, items: [
      action('Fast Healing 10', '<p>@Localize[PF2E.NPC.Abilities.Glossary.FastHealing]</p>'),
      action('+1 Status to All Saves vs. Magic', ''),
      action('Frightful Presence', '<p>90 feet, DC 30</p>', 'passive', { traits: { value: ['aura', 'emotion', 'fear', 'mental'] } }),
      action('Attack of Opportunity', '<p>The guard can make an extra +2 attack.</p>', 'reaction'),
    ] };
    automatePf2eActor(actor);
    expect(actor.items[0].system.rules).toEqual([{ key: 'FastHealing', value: 10 }]);
    expect(actor.items[1].system.rules[0].predicate).toEqual(['item:magical']);
    expect(actor.items[2].system.rules[0]).toMatchObject({ key: 'Aura', radius: 90, traits: ['emotion', 'fear', 'mental'] });
    expect(actor.items[3].system.rules).toEqual([]);
  });
});

describe('effect materialization', () => {
  it('creates nested effects in order and swaps placeholders for uuids', async () => {
    const a = pf('action', 'Inspiring Roar', '<p>Allies within 30 feet gain a +1 status bonus to attack rolls for 1 round.</p>', { actionType: { value: 'action' }, actions: { value: 1 } });
    automatePf2eItem(a);
    const created = [];
    const createItems = async ([src]) => { created.push(src); return [{ uuid: `Item.fx${created.length}` }]; };
    const n = await materializePendingEffects(a, { createItems });
    expect(n).toBe(2);
    expect(created[1].system.rules[0].effects[0].uuid).toBe('Item.fx1');
    expect(a.system.selfEffect.uuid).toBe('Item.fx2');
    expect(JSON.stringify(a)).not.toMatch(/__cfer/);
  });

  it('strips placeholders when creation fails', () => {
    const item = pf('equipment', 'Banner', '<p>Allies within 10 feet gain a +1 status bonus to AC.</p>');
    automatePf2eItem(item);
    stripPending(item);
    expect(item.system.rules[0].effects).toEqual([]);
    expect(JSON.stringify(item)).not.toMatch(/__cfer/);
  });
});

describe('dnd5e', () => {
  const d = (type, name, html, extra = {}) => ({ type, name, system: { description: { value: html }, ...extra } });

  it('builds transfer effects for constant benefits', () => {
    const item = d('equipment', 'Ring of Warmth', "<p>You have resistance to cold damage and you can't be frightened or charmed. You have darkvision out to a range of 60 feet. You gain a +1 bonus to AC and saving throws.</p>");
    automateDnd5eItem(item);
    const ch = item.effects[0].changes.map(c => [c.key, c.value]);
    expect(item.effects[0].transfer).toBe(true);
    expect(ch).toContainEqual(['system.traits.dr.value', 'cold']);
    expect(ch).toContainEqual(['system.traits.ci.value', 'frightened']);
    expect(ch).toContainEqual(['system.attributes.senses.ranges.darkvision', '60']);
    expect(ch).toContainEqual(['system.attributes.ac.bonus', '+1']);
    expect(ch).toContainEqual(['system.bonuses.abilities.save', '+1']);
  });

  it('tags ally auras for Active Auras', () => {
    const item = d('equipment', 'Banner of Valor', '<p>While you hold this banner, allies within 15 feet of you gain a +2 bonus to saving throws.</p>');
    automateDnd5eItem(item);
    expect(item.effects[0].flags.ActiveAuras).toMatchObject({ isAura: true, aura: 'Allies', radius: '15' });
  });

  it('decides who a native aura reaches', () => {
    const allies = { aura: 'Allies', radius: 15, ignoreSelf: true };
    expect(auraApplies(allies, 1, 1, false)).toBe(true);
    expect(auraApplies(allies, 1, -1, false)).toBe(false);
    expect(auraApplies(allies, 1, 1, true)).toBe(false);
    expect(auraApplies({ ...allies, ignoreSelf: false }, 1, 1, true)).toBe(true);
    expect(auraApplies({ aura: 'Enemy', radius: 10, ignoreSelf: true }, 1, -1, false)).toBe(true);
  });

  it('sets magical bonus on weapons', () => {
    const item = d('weapon', 'Blade', '<p>You gain a +2 bonus to attack and damage rolls made with this magic weapon.</p>');
    automateDnd5eItem(item);
    expect(item.system.magicalBonus).toBe('2');
  });

  it('gives NPC features real save and damage activities', () => {
    const breath = d('feat', 'Fire Breath (Recharge 5-6)', '<p>The dragon exhales fire in a 30-foot cone. Each creature in that area must make a DC 15 Dexterity saving throw, taking 42 (12d6) fire damage on a failed save, or half as much damage on a successful one.</p>', { activities: { x: { type: 'utility' } } });
    automateDnd5eItem(breath, { onActor: true });
    const act = Object.values(breath.system.activities)[0];
    expect(act.type).toBe('save');
    expect(act.save).toEqual({ ability: ['dex'], dc: { calculation: '', formula: '15' } });
    expect(act.damage.parts[0]).toMatchObject({ number: 12, denomination: 6, types: ['fire'] });
    expect(act.damage.onSave).toBe('half');
    expect(breath.system.uses.recovery[0]).toMatchObject({ period: 'recharge', formula: '5' });

    const sneak = d('feat', 'Sneak Attack (1/Turn)', '<p>The bandit deals an extra 7 (2d6) damage when it hits a target with a weapon attack and has advantage on the attack roll.</p>', { activities: { x: { type: 'utility' } } });
    automateDnd5eItem(sneak, { onActor: true });
    expect(Object.values(sneak.system.activities)[0]).toMatchObject({ type: 'damage', activation: { type: 'special' } });
  });
});
