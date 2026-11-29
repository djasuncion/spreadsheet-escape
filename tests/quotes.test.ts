import { describe, expect, it } from 'vitest';
import { actOnQuote, createQuote, recordRuleDecision, type Context, type Result, type Role, type State } from '../src/app/quotes';

const empty: State = { quotes: [], audit: [] };
const as = (role: Role, name = role.toLowerCase(), approval = 'Manager', total = 100, version = 1): Context => ({
  user: { name, role },
  now: '2026-11-29T00:00:00Z',
  price: () => ({ ok: true, price: { outputs: { total, approval }, ruleVersion: version } }),
});
const ok = (result: Result): State => {
  if (!result.ok) throw new Error(result.reason);
  return result.state;
};
const refused = (result: Result) => expect(result.ok).toBe(false);
const draft = (approval = 'Manager') => ok(createQuote(empty, as('Sales', 'sales', approval), { weight: 1 }));
const submitted = (approval = 'Manager') => ok(actOnQuote(draft(approval), as('Sales', 'sales', approval), 'Q-0001', 'submit'));

describe('quote workflow', () => {
  it('goes from draft to issued across two roles with every step logged', () => {
    let state = submitted();
    state = ok(actOnQuote(state, as('Manager'), 'Q-0001', 'approve'));
    state = ok(actOnQuote(state, as('Sales'), 'Q-0001', 'issue'));
    expect(state.quotes[0]?.status).toBe('Issued');
    expect(state.audit.map((e) => [e.action, e.role])).toEqual([
      ['create', 'Sales'], ['submit', 'Sales'], ['approve', 'Manager'], ['issue', 'Sales'],
    ]);
  });

  it('blocks self-approval even after switching role', () => {
    for (const role of ['Manager', 'Owner'] as const) {
      refused(actOnQuote(submitted(), as(role, 'sales'), 'Q-0001', 'approve'));
    }
  });

  it('needs the Owner for Owner-level quotes', () => {
    refused(actOnQuote(submitted('Owner'), as('Manager'), 'Q-0001', 'approve'));
    expect(ok(actOnQuote(submitted('Owner'), as('Owner'), 'Q-0001', 'approve')).quotes[0]?.status).toBe('Approved');
    refused(actOnQuote(submitted(), as('Sales', 'other'), 'Q-0001', 'approve'));
  });

  it('approves a quote with no approval level on submit', () => {
    expect(submitted('None').quotes[0]?.status).toBe('Approved');
  });

  it('lets a returned quote be edited and sent again', () => {
    let state = ok(actOnQuote(submitted(), as('Manager'), 'Q-0001', 'return'));
    state = ok(actOnQuote(state, as('Sales'), 'Q-0001', 'edit', { weight: 2 }));
    state = ok(actOnQuote(state, as('Sales'), 'Q-0001', 'submit'));
    expect(state.quotes[0]).toMatchObject({ status: 'Submitted', inputs: { weight: 2 } });
  });

  it('keeps an issued quote unchanged', () => {
    let state = ok(actOnQuote(submitted('None'), as('Sales'), 'Q-0001', 'issue'));
    for (const action of ['edit', 'submit', 'issue'] as const) refused(actOnQuote(state, as('Sales'), 'Q-0001', action));
    for (const action of ['approve', 'return'] as const) refused(actOnQuote(state, as('Owner'), 'Q-0001', action));
    state = ok(recordRuleDecision(state, as('Owner'), 'E3', 'keep', 'fix'));
    expect(state.quotes[0]?.price.ruleVersion).toBe(1);
  });

  it('reprices an open quote on save and logs both totals', () => {
    const state = ok(actOnQuote(draft(), as('Sales', 'sales', 'Manager', 120, 2), 'Q-0001', 'edit', { weight: 1 }));
    const entry = state.audit.find((e) => e.action === 'reprice');
    expect(entry?.before).toMatchObject({ outputs: { total: 100 }, ruleVersion: 1 });
    expect(entry?.after).toMatchObject({ outputs: { total: 120 }, ruleVersion: 2 });
  });

  it('gives no quote when no price can be given', () => {
    const blocked: Context = { ...as('Sales'), price: () => ({ ok: false, reason: 'No confirmed rule for Quote!E13' }) };
    expect(createQuote(empty, blocked, {})).toEqual({ ok: false, reason: 'No confirmed rule for Quote!E13' });
    refused(actOnQuote(draft(), blocked, 'Q-0001', 'submit'));
  });

  it('limits rule decisions to the Owner and creation to Sales', () => {
    refused(recordRuleDecision(empty, as('Manager'), 'R1', null, 'confirmed'));
    refused(createQuote(empty, as('Owner'), {}));
    refused(actOnQuote(empty, as('Sales'), 'Q-9999', 'submit'));
    refused(actOnQuote(draft(), as('Manager'), 'Q-0001', 'edit'));
    refused(actOnQuote(draft(), as('Manager'), 'Q-0001', 'issue'));
  });

  it('changes inputs only through edit', () => {
    refused(actOnQuote(draft(), as('Sales'), 'Q-0001', 'submit', { weight: 999 }));
  });

  it('refuses a price that contains an error', () => {
    const broken: Context = {
      ...as('Sales'),
      price: () => ({ ok: true, price: { outputs: { total: { error: '#N/A' }, approval: 'None' }, ruleVersion: 1 } }),
    };
    refused(createQuote(empty, broken, {}));
    refused(actOnQuote(draft(), broken, 'Q-0001', 'submit'));
  });

  it('does not let a caller change a stored quote or its history', () => {
    const inputs = { weight: 1 };
    const state = ok(createQuote(empty, as('Sales'), inputs));
    inputs.weight = 50;
    expect(state.quotes[0]?.inputs).toEqual({ weight: 1 });
    expect(state.audit[0]?.after).toMatchObject({ inputs: { weight: 1 } });
  });

  it('only ever appends to the audit trail', () => {
    const first = draft();
    const second = ok(actOnQuote(first, as('Sales'), 'Q-0001', 'submit'));
    expect(second.audit.slice(0, first.audit.length)).toEqual(first.audit);
    expect(first.audit).toHaveLength(1);
  });
});
