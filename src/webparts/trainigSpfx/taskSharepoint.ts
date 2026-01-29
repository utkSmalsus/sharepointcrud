/**
 * Task list CRUD using @pnp/sp (PnP/JS).
 *
 * Task list columns: Title, user (Lookup), Status.
 * Lookup value is sent as UserId.
 */
import type { SPRest } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/fields';

export interface LookupUser {
  id: number;
  name: string;
}

export interface TaskItem {
  id: number;
  title: string;
  status: string;
  employeeId: number | undefined;
  employeeName: string;
}

/** Ensure we have an array from list items response (PnP may return array or { value: array }). */
function asItemArray(raw: unknown): unknown[] {
  if (Array.isArray(raw)) return raw;
  if (raw && typeof raw === 'object' && 'value' in raw && Array.isArray((raw as { value: unknown[] }).value)) {
    return (raw as { value: unknown[] }).value;
  }
  return [];
}

/**
 * Get Status column choice options from the task list (for Status dropdown).
 */
export async function getStatusChoices(
  sp: SPRest,
  taskListId: string
): Promise<string[]> {
  try {
    const field = await sp.web.lists
      .getById(taskListId)
      .fields
      .getByInternalNameOrTitle('Status')();

    const raw = (field as { Choices?: { results?: string[] } | string[] }).Choices;
    if (Array.isArray(raw)) return raw.filter(Boolean);
    if (raw && typeof raw === 'object' && Array.isArray(raw.results)) {
      return raw.results.filter(Boolean);
    }
  } catch {
    // If field not found or not choice, return default
  }
  return ['New', 'Done'];
}

/**
 * Load all users (employees) from the user list for the Employee dropdown.
 * Use this to show all users from TrainingListUser in the dropdown.
 */
export async function getLookupUsers(
  sp: SPRest,
  userListTitle: string
): Promise<LookupUser[]> {
  const raw = await sp.web.lists
    .getByTitle(userListTitle)
    .items
    .select('Id', 'Title')
    .orderBy('Title', true)
    .top(5000)();

  const items = asItemArray(raw);
  return items.map((i: { Id: number; Title: string }) => ({
    id: i.Id,
    name: i.Title || '',
  }));
}

/**
 * Normalize Status from SharePoint: can be string or multi-choice { results: string[] }.
 */
function normalizeStatus(status: unknown): string {
  if (typeof status === 'string' && status) return status;
  if (status && typeof status === 'object' && 'results' in status && Array.isArray((status as { results: string[] }).results)) {
    return ((status as { results: string[] }).results).filter(Boolean).join(', ') || '—';
  }
  return '—';
}

/**
 * Load task items with expanded user lookup.
 */
export async function getTasks(
  sp: SPRest,
  taskListId: string
): Promise<TaskItem[]> {
  const raw = await sp.web.lists
    .getById(taskListId)
    .items
    .select('Id', 'Title', 'Status', 'user/Id', 'user/Title')
    .expand('user')
    .orderBy('Id', false)
    .top(5000)();

  const items = asItemArray(raw);
  console.log('[TaskTracker] Task list (expanded user)', { taskListId, count: items.length, items });
  return items.map((item: {
    Id: number;
    Title?: string;
    Status?: unknown;
    user?: { Id: number; Title?: string };
  }) => ({
    id: item.Id,
    title: item.Title || '',
    status: normalizeStatus(item.Status),
    employeeId: item.user ? item.user.Id : undefined,
    employeeName: item.user ? (item.user.Title || '') : '',
  }));
}

/**
 * Create a task item. Lookup field "user" is set via UserId.
 */
export async function createTask(
  sp: SPRest,
  taskListId: string,
  payload: { title: string; status: string; employeeId: number }
): Promise<unknown> {
  const list = sp.web.lists.getById(taskListId);
  const result = await list.items.add({
    Title: payload.title,
    Status: payload.status,
    UserId: payload.employeeId,
  });
  return result.data;
}

/**
 * Update a task item.
 */
export async function updateTask(
  sp: SPRest,
  taskListId: string,
  id: number,
  payload: { title: string; status: string; employeeId: number }
): Promise<void> {
  await sp.web.lists
    .getById(taskListId)
    .items
    .getById(id)
    .update({
      Title: payload.title,
      Status: payload.status,
      UserId: payload.employeeId,
    });
}

/**
 * Delete a task item (recycle).
 */
export async function deleteTask(
  sp: SPRest,
  taskListId: string,
  id: number
): Promise<void> {
  await sp.web.lists
    .getById(taskListId)
    .items
    .getById(id)
    .recycle();
}
