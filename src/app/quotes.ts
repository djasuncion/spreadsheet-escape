import type { Case, CellValue } from '../shared/types';

export type Role = 'Sales' | 'Manager' | 'Owner';
export type User = { name: string; role: Role };
export type Status = 'Draft' | 'Submitted' | 'Approved' | 'Returned' | 'Issued';
export type Action = 'create' | 'edit' | 'submit' | 'approve' | 'return' | 'issue' | 'configureRules';

export type Price = { outputs: Record<string, CellValue>; ruleVersion: number };
export type Quote = {
  id: string;
  createdBy: string;
  status: Status;
  inputs: Case['inputs'];
  price: Price;
};

export type AuditEntry = {
  at: string;
  who: string;
  role: Role;
  action: Action | 'reprice';
  subject: string;
  before: unknown;
  after: unknown;
};

export type State = { quotes: Quote[]; audit: readonly AuditEntry[] };
export type Result = { ok: true; state: State } | { ok: false; reason: string };

/** Prices inputs with the confirmed rules, or explains why no number can be given. */
export type Pricer = (inputs: Case['inputs']) => { ok: true; price: Price } | { ok: false; reason: string };
export type Context = { user: User; now: string; price: Pricer };

export const approvalOf = (quote: Quote): string => String(quote.price.outputs.approval ?? '');

/** The single permission check used by every action. These are demo roles, not security. */
export function refusal(user: User, action: Action, quote?: Quote): string | null {
  if (action === 'configureRules') {
    return user.role === 'Owner' ? null : 'Only the Owner can confirm rules or set Keep or Fix.';
  }
  if (action === 'create') return user.role === 'Sales' ? null : 'Only Sales can create quotes.';
  if (!quote) return 'No such quote.';
  const status = (...allowed: Status[]) =>
    allowed.includes(quote.status) ? null : `Not possible while the quote is ${quote.status}.`;

  switch (action) {
    case 'edit':
    case 'submit':
      return user.role !== 'Sales' ? 'Only Sales can do this.' : status('Draft', 'Returned');
    case 'issue':
      return user.role !== 'Sales' ? 'Only Sales can issue.' : status('Approved');
    case 'approve':
    case 'return': {
      if (user.name === quote.createdBy) return 'Nobody approves a quote they created.';
      const needed = approvalOf(quote);
      const allowed = user.role === 'Owner' || (user.role === 'Manager' && needed === 'Manager');
      return allowed ? status('Submitted') : `This quote needs ${needed} approval.`;
    }
  }
}

function record(state: State, context: Context, entry: Pick<AuditEntry, 'action' | 'subject' | 'before' | 'after'>): AuditEntry[] {
  return [...state.audit, { at: context.now, who: context.user.name, role: context.user.role, ...entry }];
}

/** A price with an error in any output is not a price. */
function priceOf(context: Context, inputs: Case['inputs']): ReturnType<Pricer> {
  const priced = context.price(inputs);
  if (!priced.ok) return priced;
  const broken = Object.entries(priced.price.outputs).find(([, v]) => v === null || typeof v === 'object');
  return broken ? { ok: false, reason: `No price: ${broken[0]} is an error.` } : priced;
}

export function createQuote(state: State, context: Context, inputs: Case['inputs']): Result {
  const reason = refusal(context.user, 'create');
  if (reason) return { ok: false, reason };
  const priced = priceOf(context, inputs);
  if (!priced.ok) return priced;
  const quote: Quote = {
    id: `Q-${String(state.quotes.length + 1).padStart(4, '0')}`,
    createdBy: context.user.name,
    status: 'Draft',
    inputs: { ...inputs },
    price: priced.price,
  };
  return {
    ok: true,
    state: {
      quotes: [...state.quotes, quote],
      audit: record(state, context, { action: 'create', subject: quote.id, before: null, after: { inputs: { ...inputs }, price: priced.price } }),
    },
  };
}

type Move = 'edit' | 'submit' | 'approve' | 'return' | 'issue';

export function actOnQuote(state: State, context: Context, id: string, action: Move, inputs?: Case['inputs']): Result {
  const quote = state.quotes.find((q) => q.id === id);
  const reason = refusal(context.user, action, quote);
  if (reason || !quote) return { ok: false, reason: reason ?? 'No such quote.' };
  // Inputs change only through edit, so every change is logged.
  if (inputs && action !== 'edit') return { ok: false, reason: 'Edit the quote to change its inputs.' };

  let next: Quote = quote;
  let audit = state.audit as AuditEntry[];
  const log = (entry: Parameters<typeof record>[2]) => {
    audit = record({ ...state, audit }, context, entry);
  };

  if (action === 'edit' || action === 'submit') {
    // Open quotes take the current rules when saved. Issued quotes are never repriced.
    const wanted = { ...(inputs ?? quote.inputs) };
    const priced = priceOf(context, wanted);
    if (!priced.ok) return priced;
    next = { ...quote, inputs: wanted, price: priced.price };
    if (action === 'edit') {
      log({ action: 'edit', subject: id, before: quote.inputs, after: next.inputs });
    }
    if (JSON.stringify(next.price) !== JSON.stringify(quote.price)) {
      log({ action: 'reprice', subject: id, before: quote.price, after: next.price });
    }
  }

  if (action !== 'edit') {
    const status: Status =
      action === 'submit'
        ? approvalOf(next) === 'None' ? 'Approved' : 'Submitted'
        : action === 'approve' ? 'Approved' : action === 'return' ? 'Returned' : 'Issued';
    log({ action, subject: id, before: quote.status, after: status });
    next = { ...next, status };
  }

  return { ok: true, state: { quotes: state.quotes.map((q) => (q.id === id ? next : q)), audit } };
}

export function recordRuleDecision(state: State, context: Context, subject: string, before: unknown, after: unknown): Result {
  const reason = refusal(context.user, 'configureRules');
  if (reason) return { ok: false, reason };
  return { ok: true, state: { ...state, audit: record(state, context, { action: 'configureRules', subject, before, after }) } };
}
