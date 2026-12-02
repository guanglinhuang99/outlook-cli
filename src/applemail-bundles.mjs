import { appleContext, appleList } from './applemail-context.mjs';
import { appleMailMessageBundle } from './applemail-read.mjs';
import { singaporeDay } from './singapore-dates.mjs';

const taskPatterns = {
  risk: /风险|预警|超限|违约|异常|回撤|触及|risk|warning|breach|limit/i,
  actionable: /请|烦请|审核|审议|反馈|确认|截止|关注|待办|action|required|review|please|deadline/i
};

export async function appleBundles(name, args, service) {
  const { level, bodyMode, bodyMaxChars, includeAttachmentText, attachmentTextMaxChars,
    contextBudgetChars, perMessageChars, kind, ...filters } = args;
  const today = name === 'applemail_today_bundle';
  if (today) {
    filters.date = singaporeDay(new Date());
    filters.inboxOnly = !filters.mailbox;
  }
  if (kind === 'unread') filters.unread = true;
  filters.limit ??= 20;
  filters.inboxOnly ??= false;
  if (level === 'metadata') {
    return appleContext({ ...filters, mode: 'metadata', contextBudgetChars, perMessageChars }, service);
  }
  const page = await appleList(filters, service);
  const items = [];
  const duplicateGroups = {};
  const pattern = taskPatterns[kind];
  for (const row of page.items) {
    const { message } = await appleMailMessageBundle(service.call, {
      id: row.id, level: level ?? (today ? 'full' : 'summary'), bodyMode, bodyMaxChars,
      includeAttachmentText, attachmentTextMaxChars
    }, service.workflowCall);
    if (!message) throw new Error('Selected Outlook message is no longer available. Repeat the query.');
    if (pattern && !pattern.test([message.subject, message.summaryText].join('\n'))) continue;
    items.push(message);
    if (message.duplicateGroupId) (duplicateGroups[message.duplicateGroupId] ??= []).push(message.id);
  }
  return { ...(today ? { date: filters.date } : {}), ...(kind ? { kind } : {}),
    items, count: items.length, nextCursor: page.nextCursor, duplicateGroups };
}
