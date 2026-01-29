import * as React from 'react';
import { useEffect, useState } from 'react';
import type { SPRest } from '@pnp/sp';

import { createTask, deleteTask, getLookupUsers, getStatusChoices, getTasks, updateTask } from '../taskSharepoint';

// --- Types ---
interface Task {
  id: number;
  title: string;
  employeeId: number;
  employeeName: string;
  /** Status can be single or multi-choice; display as string. */
  status: string;
}

interface User {
  id: number;
  name: string;
}

type Tab = 'tasks' | 'users';

interface AppProps {
  sp: SPRest;
  currentUserDisplayName?: string;
  /** Title of the list that the task "user" (employee) lookup uses. Set in web part properties. */
  userListTitle: string;
}

// --- SharePoint config ---
// Your task list ID (GUID)
const TASK_LIST_ID = 'D0A446F1-AF97-424B-BF1D-BF07D6110CD3';
// User list for Employee dropdown (task "user" lookup points to this list)
const DEFAULT_USER_LIST_TITLE = 'TrainingListUser';

// --- Components ---

const Header: React.FC<{ activeTab: Tab; currentUserDisplayName?: string }> = ({ activeTab, currentUserDisplayName }) => (
  <header className="mb-4">
    <h3 className="fw-bold text-primary">
      {activeTab === 'tasks' ? 'Employee Task Tracker' : 'User Management'}
    </h3>
    <p className="text-muted border-bottom pb-2 small">Hello, {currentUserDisplayName || 'User'}</p>
  </header>
);

/**
 * User Management Component
 */
const UserManagement: React.FC<{ 
  users: User[], 
  onAddUser: (name: string) => void, 
  onDeleteUser: (id: number) => void 
}> = ({ users, onAddUser, onDeleteUser }) => {
  const [newUserName, setNewUserName] = useState('');

  const handleSubmit = (e: React.FormEvent): void => {
    e.preventDefault();
    if (!newUserName.trim()) return;
    onAddUser(newUserName.trim());
    setNewUserName('');
  };

  return (
    <div className="animate-fade-in">
      <section className="bg-light p-4 rounded shadow-sm mb-4">
        <form onSubmit={handleSubmit} className="row g-3 align-items-end">
          <div className="col-md-9">
            <label className="form-label fw-semibold">Add New Employee</label>
            <input 
              type="text" 
              className="form-control" 
              placeholder="Enter full name"
              value={newUserName}
              onChange={(e) => setNewUserName(e.target.value)}
            />
          </div>
          <div className="col-md-3">
            <button type="submit" className="btn btn-primary w-100">Add User</button>
          </div>
        </form>
      </section>

      <section className="table-responsive rounded border">
        <table className="table table-hover mb-0">
          <thead className="table-light">
            <tr>
              <th>Name</th>
              <th className="text-end">Actions</th>
            </tr>
          </thead>
          <tbody>
            {users.map(user => (
              <tr key={user.id}>
                <td className="align-middle">{user.name}</td>
                <td className="text-end">
                  <button 
                    className="btn btn-sm btn-outline-danger"
                    onClick={() => onDeleteUser(user.id)}
                  >
                    Remove
                  </button>
                </td>
              </tr>
            ))}
            {users.length === 0 && (
              <tr><td colSpan={2} className="text-center py-3 text-muted">No users added yet.</td></tr>
            )}
          </tbody>
        </table>
      </section>
    </div>
  );
};

/**
 * Task Form Component
 * Status dropdown options come from task list Status column (getStatusChoices).
 * Employee dropdown options come from user list (getLookupUsers).
 */
interface TaskFormProps {
  onSave: (task: { title: string; employeeId: number; status: string }) => Promise<void>;
  editTask: Task | undefined;
  onCancelEdit: () => void;
  /** Options for Status dropdown – from task list Status column */
  statusOptions: string[];
  /** Options for Employee dropdown – from user list (lookup source) */
  availableUsers: User[];
}

const TaskForm: React.FC<TaskFormProps> = ({ onSave, editTask, onCancelEdit, statusOptions, availableUsers }) => {
  const [title, setTitle] = useState('');
  const [employeeId, setEmployeeId] = useState<string>('');
  const [status, setStatus] = useState<string>('');
  const [isSaving, setIsSaving] = useState(false);

  useEffect(() => {
    if (editTask) {
      setTitle(editTask.title);
      setEmployeeId(String(editTask.employeeId ?? ''));
      // Set status: use task's value; if multi-choice "A, B" use first for single-select
      const taskStatus = (editTask.status || '').trim();
      const firstChoice = taskStatus.split(',')[0].trim();
      setStatus(firstChoice || (statusOptions[0] ?? ''));
    } else {
      setTitle('');
      setEmployeeId('');
      setStatus(statusOptions[0] ?? '');
    }
  }, [editTask, statusOptions]);

  const handleSubmit = async (e: React.FormEvent): Promise<void> => {
    e.preventDefault();
    const employeeIdNum = Number(employeeId);
    if (!title || !employeeId || isNaN(employeeIdNum) || employeeIdNum <= 0) {
      alert('Fill in task name and select an employee!');
      return;
    }

    setIsSaving(true);
    try {
      await onSave({ title, employeeId: employeeIdNum, status });
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <section className="bg-light p-4 rounded shadow-sm mb-4">
      <form onSubmit={handleSubmit} className="row g-3">
        <div className="col-md-4">
          <label className="form-label fw-semibold">Task Name</label>
          <input 
            type="text" 
            className="form-control" 
            value={title}
            onChange={(e) => setTitle(e.target.value)}
            placeholder="What needs doing?"
          />
        </div>
        <div className="col-md-3">
          <label className="form-label fw-semibold">Employee</label>
          <select 
            className="form-select"
            value={employeeId}
            onChange={(e) => setEmployeeId(e.target.value)}
          >
            <option value="">Select...</option>
            {availableUsers.map(user => (
              <option key={user.id} value={String(user.id)}>{user.name}</option>
            ))}
          </select>
        </div>
        <div className="col-md-2">
          <label className="form-label fw-semibold">Status</label>
          <select 
            className="form-select"
            value={status}
            onChange={(e) => setStatus(e.target.value)}
          >
            {statusOptions.length === 0 && <option value="">—</option>}
            {statusOptions.map(opt => (
              <option key={opt} value={opt}>{opt}</option>
            ))}
          </select>
        </div>
        <div className="col-md-3 d-flex align-items-end gap-2">
          <button disabled={isSaving} type="submit" className={`btn w-100 ${editTask ? 'btn-warning' : 'btn-success'}`}>
            {isSaving ? 'Saving...' : (editTask ? 'Update' : 'Save')}
          </button>
          {editTask && (
            <button disabled={isSaving} type="button" className="btn btn-secondary" onClick={onCancelEdit}>Cancel</button>
          )}
        </div>
      </form>
    </section>
  );
};

/**
 * Task Table Component
 */
const TaskTable: React.FC<{ tasks: Task[], onEdit: (t: Task) => void, onDelete: (id: number) => void }> = ({ tasks, onEdit, onDelete }) => (
  <section className="table-responsive rounded border shadow-sm">
    <table className="table table-hover mb-0 bg-white">
      <thead className="table-dark">
        <tr>
          <th>Task</th>
          <th>Owner</th>
          <th>Status</th>
          <th className="text-end">Actions</th>
        </tr>
      </thead>
      <tbody>
        {tasks.map(task => (
          <tr key={task.id}>
            <td className="align-middle fw-medium">{task.title}</td>
            <td className="align-middle text-secondary">{task.employeeName}</td>
            <td className="align-middle">
              <span className={`badge rounded-pill ${task.status === 'Done' ? 'bg-success' : task.status === 'In Progress' ? 'bg-info' : 'bg-primary'}`}>
                {task.status}
              </span>
            </td>
            <td className="text-end">
              <button className="btn btn-sm btn-link text-warning me-2" onClick={() => onEdit(task)}>Edit</button>
              <button className="btn btn-sm btn-link text-danger" onClick={() => onDelete(task.id)}>Delete</button>
            </td>
          </tr>
        ))}
        {tasks.length === 0 && (
          <tr><td colSpan={4} className="text-center py-4 text-muted">No tasks tracked.</td></tr>
        )}
      </tbody>
    </table>
  </section>
);

// --- Main App ---

const App: React.FC<AppProps> = ({ sp, currentUserDisplayName, userListTitle }) => {
  const [activeTab, setActiveTab] = useState<Tab>('tasks');
  const [users, setUsers] = useState<User[]>([]);
  const [tasks, setTasks] = useState<Task[]>([]);
  const [statusOptions, setStatusOptions] = useState<string[]>([]);
  const [editingTask, setEditingTask] = useState<Task | undefined>(undefined);
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [error, setError] = useState<string>('');

  const getErrorMessage = (e: unknown): string => {
    if (e && typeof e === 'object' && 'message' in e && typeof (e as { message?: unknown }).message === 'string') {
      return (e as { message: string }).message;
    }
    return 'Unexpected error.';
  };

  const loadAll = async (): Promise<void> => {
    setIsLoading(true);
    setError('');
    const userListTitleTrimmed = (userListTitle || '').trim() || DEFAULT_USER_LIST_TITLE;
    console.log('[TaskTracker] loadAll start', { userListTitle: userListTitleTrimmed });
    try {
      const [lookupUsers, statusChoices, spTasks] = await Promise.all([
        getLookupUsers(sp, userListTitleTrimmed),
        getStatusChoices(sp, TASK_LIST_ID),
        getTasks(sp, TASK_LIST_ID),
      ]);
      console.log('[TaskTracker] loadAll done', {
        employees: lookupUsers.length,
        statusOptions: statusChoices.length,
        tasks: spTasks.length,
      });
      setUsers(lookupUsers);
      setStatusOptions(statusChoices);
      setTasks(spTasks.map((t: { id: number; title: string; status?: string; employeeId?: number | null; employeeName?: string }) => ({
        id: t.id,
        title: t.title,
        status: t.status || '—',
        employeeId: t.employeeId || 0,
        employeeName: t.employeeName || '',
      })));
    } catch (e: unknown) {
      console.error('[TaskTracker] loadAll error', e);
      setError(getErrorMessage(e) || 'Failed to load data from SharePoint.');
    } finally {
      setIsLoading(false);
    }
  };

  useEffect(() => {
    loadAll().catch(() => undefined);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [userListTitle]);

  const handleSaveTask = async (taskData: { title: string; employeeId: number; status: string }): Promise<void> => {
    setError('');
    try {
      if (editingTask) {
        await updateTask(sp, TASK_LIST_ID, editingTask.id, taskData);
        setEditingTask(undefined);
      } else {
        await createTask(sp, TASK_LIST_ID, {
          title: taskData.title,
          status: taskData.status,
          employeeId: taskData.employeeId,
        });
      }
      await loadAll();
    } catch (e: unknown) {
      setError(getErrorMessage(e) || 'Failed to save task.');
      throw e;
    }
  };

  const handleDeleteTask = async (id: number): Promise<void> => {
    if (!confirm('Delete this task?')) return;
    setError('');
    try {
      await deleteTask(sp, TASK_LIST_ID, id);
      setTasks(tasks.filter(t => t.id !== id));
      if (editingTask?.id === id) setEditingTask(undefined);
    } catch (e: unknown) {
      setError(getErrorMessage(e) || 'Failed to delete task.');
    }
  };

  // Users CRUD not requested yet — keep Manage Users tab as read-only list for now.
  const handleAddUser = (): void => alert('User CRUD not implemented yet (Task tab CRUD is done first).');
  const handleDeleteUser = (): void => alert('User CRUD not implemented yet (Task tab CRUD is done first).');

  return (
    <div className="container py-5">
      <div className="row justify-content-center">
        <div className="col-lg-10">
          <div className="card shadow-lg border-0">
            {/* Tabs Navigation */}
            <div className="card-header bg-white p-0">
              <ul className="nav nav-tabs nav-fill px-3 pt-3">
                <li className="nav-item">
                  <button 
                    className={`nav-link fw-bold ${activeTab === 'tasks' ? 'active text-primary' : 'text-secondary'}`}
                    onClick={() => setActiveTab('tasks')}
                  >
                    Task Tracker
                  </button>
                </li>
                <li className="nav-item">
                  <button 
                    className={`nav-link fw-bold ${activeTab === 'users' ? 'active text-primary' : 'text-secondary'}`}
                    onClick={() => setActiveTab('users')}
                  >
                    Manage Users
                  </button>
                </li>
              </ul>
            </div>

            <div className="card-body p-4 p-md-5">
              <Header activeTab={activeTab} currentUserDisplayName={currentUserDisplayName} />

              {error && (
                <div className="alert alert-danger" role="alert" style={{ whiteSpace: 'pre-wrap' }}>
                  {error}
                </div>
              )}

              {activeTab === 'tasks' ? (
                <>
                  {isLoading ? (
                    <div className="text-muted mb-3">Loading tasks...</div>
                  ) : null}
                  <TaskForm 
                    onSave={handleSaveTask} 
                    editTask={editingTask} 
                    onCancelEdit={() => setEditingTask(undefined)}
                    statusOptions={statusOptions}
                    availableUsers={users}
                  />
                  <TaskTable 
                    tasks={tasks} 
                    onEdit={setEditingTask} 
                    onDelete={handleDeleteTask} 
                  />
                </>
              ) : (
                <UserManagement 
                  users={users} 
                  onAddUser={() => handleAddUser()} 
                  onDeleteUser={() => handleDeleteUser()} 
                />
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default App;
