import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  Users,
  UserPlus,
  History,
  ShieldCheck,
  CheckCircle2,
  Ban,
  Trash2,
  RefreshCw,
  Mail,
  AlertCircle,
  Edit3,
  X,
  Save,
} from 'lucide-react';
import {
  LoginLogEntry,
  SchoolUserAccount,
  StaffInvite,
  UserAccountStatus,
  UserRole,
} from '../types/governance';
import {
  createOrUpdateStaffInvite,
  deleteSchoolUserByAdmin,
  deleteStaffInvite,
  getRoleLabelKm,
  getStatusLabelKm,
  listLoginLogs,
  listSchoolUsers,
  listStaffInvites,
  updateSchoolUserByManager,
} from '../services/schoolUsers';

interface UsersManagementViewProps {
  currentUser: SchoolUserAccount;
  onPendingCountChange?: (count: number) => void;
  onNotify: (type: 'success' | 'error', message: string) => void;
}

type ManagementTab = 'users' | 'invites' | 'logs';

export const UsersManagementView: React.FC<UsersManagementViewProps> = ({
  currentUser,
  onPendingCountChange,
  onNotify,
}) => {
  const [activeTab, setActiveTab] = useState<ManagementTab>('users');
  const [users, setUsers] = useState<SchoolUserAccount[]>([]);
  const [invites, setInvites] = useState<StaffInvite[]>([]);
  const [logs, setLogs] = useState<LoginLogEntry[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [busyId, setBusyId] = useState<string | null>(null);

  // Pre-authorization Invite form state
  const [inviteEmail, setInviteEmail] = useState('');
  const [inviteName, setInviteName] = useState('');
  const [inviteRole, setInviteRole] = useState<'teacher' | 'principal'>('teacher');
  const [inviteClass, setInviteClass] = useState('');
  const [inviteSubject, setInviteSubject] = useState('');
  const [isSubmittingInvite, setIsSubmittingInvite] = useState(false);

  // Edit user modal state
  const [editingUser, setEditingUser] = useState<SchoolUserAccount | null>(null);
  const [editName, setEditName] = useState('');
  const [editRole, setEditRole] = useState<UserRole>('teacher');
  const [editStatus, setEditStatus] = useState<UserAccountStatus>('active');
  const [editClass, setEditClass] = useState('');
  const [editSubject, setEditSubject] = useState('');
  const [editPhone, setEditPhone] = useState('');

  // Inline delete confirmation state (never use window.confirm)
  const [confirmDeleteUser, setConfirmDeleteUser] = useState<SchoolUserAccount | null>(null);

  const isAdmin = currentUser.role === 'admin';

  const loadAll = useCallback(async () => {
    setIsLoading(true);
    try {
      const [userList, inviteList, logList] = await Promise.all([
        listSchoolUsers(),
        listStaffInvites(),
        listLoginLogs(true, currentUser.uid),
      ]);
      setUsers(userList);
      setInvites(inviteList);
      setLogs(logList);
      if (onPendingCountChange) {
        onPendingCountChange(userList.filter((u) => u.status === 'pending').length);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'មិនអាចទាញយកបញ្ជីអ្នកប្រើប្រាស់បានទេ។';
      onNotify('error', msg);
    } finally {
      setIsLoading(false);
    }
  }, [currentUser.uid, onNotify, onPendingCountChange]);

  useEffect(() => {
    void loadAll();
  }, [loadAll]);

  const stats = useMemo(() => {
    const active = users.filter((u) => u.status === 'active').length;
    const pending = users.filter((u) => u.status === 'pending').length;
    const principals = users.filter(
      (u) => u.status === 'active' && (u.role === 'admin' || u.role === 'principal')
    ).length;
    const teachers = users.filter((u) => u.status === 'active' && u.role === 'teacher').length;
    return { active, pending, principals, teachers };
  }, [users]);

  const handleQuickApprove = async (target: SchoolUserAccount, role: 'teacher' | 'principal') => {
    setBusyId(target.uid);
    try {
      await updateSchoolUserByManager(target.uid, {
        displayName: target.displayName,
        role,
        status: 'active',
        assignedClass: target.assignedClass,
        subject: target.subject,
        phone: target.phone,
      });
      onNotify('success', `បានអនុម័តគណនី «${target.displayName}» ជា ${getRoleLabelKm(role)} រួចរាល់។`);
      await loadAll();
    } catch {
      onNotify('error', 'មិនអាចអនុម័តគណនីនេះបានទេ។');
    } finally {
      setBusyId(null);
    }
  };

  const handleToggleSuspend = async (target: SchoolUserAccount) => {
    if (target.uid === currentUser.uid) return;
    if (target.role === 'admin' && !isAdmin) return;
    const nextStatus: UserAccountStatus = target.status === 'suspended' ? 'active' : 'suspended';
    setBusyId(target.uid);
    try {
      await updateSchoolUserByManager(target.uid, {
        displayName: target.displayName,
        role: target.role,
        status: nextStatus,
        assignedClass: target.assignedClass,
        subject: target.subject,
        phone: target.phone,
      });
      onNotify(
        'success',
        nextStatus === 'suspended'
          ? `បានផ្អាកការប្រើប្រាស់គណនី «${target.displayName}»។`
          : `បានបើកដំណើរការគណនី «${target.displayName}» ឡើងវិញ។`
      );
      await loadAll();
    } catch {
      onNotify('error', 'មិនអាចផ្លាស់ប្តូរស្ថានភាពគណនីនេះបានទេ។');
    } finally {
      setBusyId(null);
    }
  };

  const openEditModal = (u: SchoolUserAccount) => {
    setEditingUser(u);
    setEditName(u.displayName);
    setEditRole(u.role);
    setEditStatus(u.status);
    setEditClass(u.assignedClass);
    setEditSubject(u.subject);
    setEditPhone(u.phone);
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingUser) return;
    setBusyId(editingUser.uid);
    try {
      await updateSchoolUserByManager(editingUser.uid, {
        displayName: editName.trim() || editingUser.displayName,
        role: editRole,
        status: editStatus,
        assignedClass: editClass.trim(),
        subject: editSubject.trim(),
        phone: editPhone.trim(),
      });
      onNotify('success', `បានធ្វើបច្ចុប្បន្នភាពគណនី «${editName.trim() || editingUser.displayName}» រួចរាល់។`);
      setEditingUser(null);
      await loadAll();
    } catch {
      onNotify('error', 'មិនអាចរក្សាទុកការកែប្រែគណនីបានទេ។');
    } finally {
      setBusyId(null);
    }
  };

  const handleConfirmDelete = async () => {
    if (!confirmDeleteUser || !isAdmin) return;
    setBusyId(confirmDeleteUser.uid);
    try {
      await deleteSchoolUserByAdmin(confirmDeleteUser.uid);
      onNotify('success', `បានលុបគណនី «${confirmDeleteUser.displayName}» ចេញពីប្រព័ន្ធរួចរាល់។`);
      setConfirmDeleteUser(null);
      await loadAll();
    } catch {
      onNotify('error', 'មិនអាចលុបគណនីនេះបានទេ។');
    } finally {
      setBusyId(null);
    }
  };

  const handleAddInvite = async (e: React.FormEvent) => {
    e.preventDefault();
    setIsSubmittingInvite(true);
    try {
      await createOrUpdateStaffInvite(currentUser.uid, {
        email: inviteEmail,
        displayName: inviteName,
        role: inviteRole,
        assignedClass: inviteClass,
        subject: inviteSubject,
      });
      onNotify(
        'success',
        `បានអនុញ្ញាតអ៊ីមែល «${inviteEmail.trim().toLowerCase()}» ជាមុនរួចរាល់។ ពេលចូលគណនី Google នឹងទទួលបានសិទ្ធិភ្លាមៗ។`
      );
      setInviteEmail('');
      setInviteName('');
      setInviteClass('');
      setInviteSubject('');
      await loadAll();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'មិនអាចបង្កើតការអញ្ជើញបានទេ។';
      onNotify('error', msg);
    } finally {
      setIsSubmittingInvite(false);
    }
  };

  const handleRemoveInvite = async (invite: StaffInvite) => {
    setBusyId(invite.inviteId);
    try {
      await deleteStaffInvite(invite.inviteId);
      onNotify('success', `បានដកសិទ្ធិអញ្ជើញសម្រាប់ «${invite.email}» រួចរាល់។`);
      await loadAll();
    } catch {
      onNotify('error', 'មិនអាចលុបការអញ្ជើញនេះបានទេ។');
    } finally {
      setBusyId(null);
    }
  };

  const formatDateTime = (iso: string | null) => {
    if (!iso) return '—';
    try {
      return new Date(iso).toLocaleString('km-KH', {
        year: 'numeric',
        month: '2-digit',
        day: '2-digit',
        hour: '2-digit',
        minute: '2-digit',
      });
    } catch {
      return iso.slice(0, 16).replace('T', ' ');
    }
  };

  return (
    <div className="space-y-6">
      {/* Header & KPI Strip */}
      <div className="bg-white border border-slate-200 rounded-xl p-6">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-2 text-xs font-semibold text-blue-900">
              <ShieldCheck className="w-4 h-4" />
              <span>ប្រព័ន្ធគ្រប់គ្រងសិទ្ធិតាមតួនាទី (Role-Based Access Control)</span>
            </div>
            <h2 className="text-xl font-bold text-slate-900 mt-1">
              គ្រប់គ្រងគណនីអ្នកប្រើប្រាស់ ការអញ្ជើញគ្រូ និងប្រវត្តិចូលប្រើប្រាស់
            </h2>
          </div>

          <button
            type="button"
            onClick={loadAll}
            disabled={isLoading}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer disabled:opacity-50 self-start"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${isLoading ? 'animate-spin' : ''}`} />
            <span>ផ្ទុកបញ្ជីឡើងវិញ</span>
          </button>
        </div>

        <div className="mt-5 grid grid-cols-2 lg:grid-cols-4 gap-4">
          <div className="p-4 rounded-lg bg-slate-50 border border-slate-200">
            <p className="text-xs text-slate-500">គណនីសកម្មសរុប</p>
            <p className="text-2xl font-bold text-slate-900 mt-1">{stats.active}</p>
          </div>
          <div className="p-4 rounded-lg bg-amber-50 border border-amber-200">
            <p className="text-xs text-amber-800">កំពុងរង់ចាំអនុម័ត</p>
            <p className="text-2xl font-bold text-amber-900 mt-1">{stats.pending}</p>
          </div>
          <div className="p-4 rounded-lg bg-blue-50 border border-blue-200">
            <p className="text-xs text-blue-900">គណៈគ្រប់គ្រង / នាយក</p>
            <p className="text-2xl font-bold text-blue-950 mt-1">{stats.principals}</p>
          </div>
          <div className="p-4 rounded-lg bg-emerald-50 border border-emerald-200">
            <p className="text-xs text-emerald-800">គ្រូបង្រៀនសកម្ម</p>
            <p className="text-2xl font-bold text-emerald-950 mt-1">{stats.teachers}</p>
          </div>
        </div>
      </div>

      {/* Sub-Navigation Tabs */}
      <div className="flex flex-wrap gap-2 border-b border-slate-200 pb-3">
        <button
          type="button"
          onClick={() => setActiveTab('users')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-sm font-medium rounded-lg transition-colors cursor-pointer ${
            activeTab === 'users'
              ? 'bg-blue-900 text-white'
              : 'bg-white border border-slate-200 text-slate-700 hover:bg-slate-50'
          }`}
        >
          <Users className="w-4 h-4" />
          <span>បញ្ជីគណនី ({users.length})</span>
          {stats.pending > 0 && (
            <span className="px-1.5 py-0.5 text-xs font-bold bg-amber-500 text-white rounded">
              {stats.pending}
            </span>
          )}
        </button>

        <button
          type="button"
          onClick={() => setActiveTab('invites')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-sm font-medium rounded-lg transition-colors cursor-pointer ${
            activeTab === 'invites'
              ? 'bg-blue-900 text-white'
              : 'bg-white border border-slate-200 text-slate-700 hover:bg-slate-50'
          }`}
        >
          <UserPlus className="w-4 h-4" />
          <span>អញ្ជើញគ្រូ / គណៈគ្រប់គ្រងជាមុន ({invites.length})</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveTab('logs')}
          className={`inline-flex items-center gap-2 px-4 py-2 text-sm font-medium rounded-lg transition-colors cursor-pointer ${
            activeTab === 'logs'
              ? 'bg-blue-900 text-white'
              : 'bg-white border border-slate-200 text-slate-700 hover:bg-slate-50'
          }`}
        >
          <History className="w-4 h-4" />
          <span>ប្រវត្តិចូលប្រើប្រាស់ ({logs.length})</span>
        </button>
      </div>

      {/* TAB 1: REGISTERED USERS */}
      {activeTab === 'users' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-4 py-3 font-semibold">ឈ្មោះ និងអ៊ីមែល Google</th>
                  <th className="px-4 py-3 font-semibold">តួនាទី</th>
                  <th className="px-4 py-3 font-semibold">ថ្នាក់ / មុខវិជ្ជា</th>
                  <th className="px-4 py-3 font-semibold">ស្ថានភាព</th>
                  <th className="px-4 py-3 font-semibold">ចូលចុងក្រោយ</th>
                  <th className="px-4 py-3 font-semibold text-right">សកម្មភាព</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {users.map((u) => {
                  const isSelf = u.uid === currentUser.uid;
                  const canManage = isAdmin || u.role !== 'admin';
                  return (
                    <tr key={u.uid} className="hover:bg-slate-50/70">
                      <td className="px-4 py-3">
                        <p className="font-semibold text-slate-900">
                          {u.displayName} {isSelf && '(អ្នក)'}
                        </p>
                        <p className="text-slate-500">{u.email}</p>
                        {u.phone && <p className="text-slate-400">{u.phone}</p>}
                      </td>
                      <td className="px-4 py-3">
                        <span
                          className={`inline-block px-2 py-0.5 rounded font-medium ${
                            u.role === 'admin' || u.role === 'principal'
                              ? 'bg-blue-50 text-blue-900'
                              : u.role === 'teacher'
                              ? 'bg-emerald-50 text-emerald-800'
                              : 'bg-amber-50 text-amber-800'
                          }`}
                        >
                          {getRoleLabelKm(u.role)}
                        </span>
                        {u.status === 'pending' && (
                          <p className="text-[11px] text-slate-500 mt-1">
                            ស្នើសុំ៖{' '}
                            {u.requestedRole === 'principal' ? 'គណៈគ្រប់គ្រង / នាយក' : 'គ្រូបង្រៀន'}
                          </p>
                        )}
                      </td>
                      <td className="px-4 py-3 text-slate-700">
                        <p>{u.assignedClass || '—'}</p>
                        <p className="text-slate-500">{u.subject || ''}</p>
                      </td>
                      <td className="px-4 py-3">
                        <span
                          className={`inline-block px-2 py-0.5 rounded font-medium ${
                            u.status === 'active'
                              ? 'bg-emerald-50 text-emerald-800'
                              : u.status === 'suspended'
                              ? 'bg-red-50 text-red-800'
                              : 'bg-amber-50 text-amber-800'
                          }`}
                        >
                          {getStatusLabelKm(u.status)}
                        </span>
                      </td>
                      <td className="px-4 py-3 text-slate-500 whitespace-nowrap">
                        {formatDateTime(u.lastLoginAt)}
                      </td>
                      <td className="px-4 py-3 text-right">
                        <div className="inline-flex items-center gap-1.5 flex-wrap justify-end">
                          {u.status === 'pending' && (
                            <>
                              <button
                                type="button"
                                disabled={busyId === u.uid}
                                onClick={() => handleQuickApprove(u, 'teacher')}
                                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-white bg-emerald-700 hover:bg-emerald-800 rounded cursor-pointer disabled:opacity-50"
                              >
                                <CheckCircle2 className="w-3.5 h-3.5" />
                                <span>អនុម័តជាគ្រូ</span>
                              </button>
                              <button
                                type="button"
                                disabled={busyId === u.uid}
                                onClick={() => handleQuickApprove(u, 'principal')}
                                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-white bg-blue-900 hover:bg-blue-800 rounded cursor-pointer disabled:opacity-50"
                              >
                                <CheckCircle2 className="w-3.5 h-3.5" />
                                <span>អនុម័តជានាយក</span>
                              </button>
                            </>
                          )}

                          {canManage && (
                            <button
                              type="button"
                              onClick={() => openEditModal(u)}
                              title="កែសម្រួលតួនាទី និងព័ត៌មាន"
                              className="p-1.5 text-slate-600 hover:text-blue-900 hover:bg-slate-100 rounded cursor-pointer"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                            </button>
                          )}

                          {!isSelf && canManage && u.status !== 'pending' && (
                            <button
                              type="button"
                              disabled={busyId === u.uid}
                              onClick={() => handleToggleSuspend(u)}
                              title={u.status === 'suspended' ? 'បើកដំណើរការវិញ' : 'ផ្អាកគណនី'}
                              className={`p-1.5 rounded cursor-pointer ${
                                u.status === 'suspended'
                                  ? 'text-emerald-700 hover:bg-emerald-50'
                                  : 'text-amber-700 hover:bg-amber-50'
                              }`}
                            >
                              <Ban className="w-3.5 h-3.5" />
                            </button>
                          )}

                          {isAdmin && !isSelf && (
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteUser(u)}
                              title="លុបគណនី"
                              className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
                {users.length === 0 && !isLoading && (
                  <tr>
                    <td colSpan={6} className="px-4 py-8 text-center text-slate-500">
                      មិនទាន់មានគណនីអ្នកប្រើប្រាស់ផ្សេងទៀតទេ។
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 2: PRE-AUTHORIZED STAFF INVITES */}
      {activeTab === 'invites' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
          <form
            onSubmit={handleAddInvite}
            className="lg:col-span-5 bg-white border border-slate-200 rounded-xl p-6 space-y-4 self-start"
          >
            <div className="flex items-center gap-2">
              <Mail className="w-4 h-4 text-blue-900" />
              <h3 className="text-sm font-bold text-slate-900">
                អនុញ្ញាតអ៊ីមែលគ្រូ / គណៈគ្រប់គ្រងជាមុន
              </h3>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              បញ្ចូលអ៊ីមែល Google របស់លោកគ្រូ អ្នកគ្រូ ឬនាយករង។ នៅពេលពួកគាត់ចូល Login ដោយគណនី Google
              នោះ ប្រព័ន្ធនឹងផ្ដល់សិទ្ធិប្រើប្រាស់ដោយស្វ័យប្រវត្តិ។
            </p>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                អ៊ីមែល Google *
              </label>
              <input
                type="email"
                required
                maxLength={200}
                placeholder="teacher.name@gmail.com"
                value={inviteEmail}
                onChange={(e) => setInviteEmail(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ឈ្មោះពេញ *
              </label>
              <input
                type="text"
                required
                maxLength={120}
                placeholder="ឧ. លោកគ្រូ សុខ ដារ៉ា"
                value={inviteName}
                onChange={(e) => setInviteName(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">តួនាទី *</label>
              <select
                value={inviteRole}
                onChange={(e) => setInviteRole(e.target.value as 'teacher' | 'principal')}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
              >
                <option value="teacher">គ្រូបង្រៀន (សៀវភៅគ្រូ ៦ ក្បាល + សិស្ស + វត្តមាន)</option>
                <option value="principal">នាយកសាលា / គណៈគ្រប់គ្រង (សិទ្ធិពេញលេញទាំង ១២ សៀវភៅ)</option>
              </select>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  ថ្នាក់ទទួលបន្ទុក
                </label>
                <input
                  type="text"
                  maxLength={60}
                  placeholder="ឧ. 12A"
                  value={inviteClass}
                  onChange={(e) => setInviteClass(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">មុខវិជ្ជា</label>
                <input
                  type="text"
                  maxLength={80}
                  placeholder="ឧ. គណិតវិទ្យា"
                  value={inviteSubject}
                  onChange={(e) => setInviteSubject(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                />
              </div>
            </div>

            <button
              type="submit"
              disabled={isSubmittingInvite}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg disabled:opacity-60 cursor-pointer"
            >
              <UserPlus className="w-4 h-4" />
              <span>{isSubmittingInvite ? 'កំពុងរក្សាទុក...' : 'បន្ថែមសិទ្ធិចូលប្រើប្រាស់'}</span>
            </button>

            <div className="p-3 bg-blue-50 border border-blue-200 rounded-lg text-xs text-blue-900 flex items-start gap-2">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
              <span>
                កុំភ្លេចចែករំលែក (Share) ឯកសារ Google Sheet របស់សាលាទៅកាន់អ៊ីមែលគ្រូជា Editor
                ដើម្បីឱ្យពួកគាត់អាចអាន និងកត់ត្រាទិន្នន័យសិស្សបាន។
              </span>
            </div>
          </form>

          <div className="lg:col-span-7 bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-5 py-4 border-b border-slate-200 bg-slate-50">
              <h3 className="text-sm font-bold text-slate-900">
                បញ្ជីអ៊ីមែលដែលបានអនុញ្ញាតជាមុន ({invites.length})
              </h3>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-left text-xs">
                <thead className="bg-slate-50/60 border-b border-slate-200 text-slate-600">
                  <tr>
                    <th className="px-4 py-3 font-semibold">ឈ្មោះ និងអ៊ីមែល</th>
                    <th className="px-4 py-3 font-semibold">តួនាទី</th>
                    <th className="px-4 py-3 font-semibold">ថ្នាក់ / មុខវិជ្ជា</th>
                    <th className="px-4 py-3 font-semibold text-right">លុប</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {invites.map((inv) => (
                    <tr key={inv.inviteId} className="hover:bg-slate-50/70">
                      <td className="px-4 py-3">
                        <p className="font-semibold text-slate-900">{inv.displayName}</p>
                        <p className="text-slate-500">{inv.email}</p>
                      </td>
                      <td className="px-4 py-3">
                        <span
                          className={`inline-block px-2 py-0.5 rounded font-medium ${
                            inv.role === 'principal'
                              ? 'bg-blue-50 text-blue-900'
                              : 'bg-emerald-50 text-emerald-800'
                          }`}
                        >
                          {getRoleLabelKm(inv.role)}
                        </span>
                      </td>
                      <td className="px-4 py-3 text-slate-600">
                        {inv.assignedClass || '—'} {inv.subject ? `· ${inv.subject}` : ''}
                      </td>
                      <td className="px-4 py-3 text-right">
                        <button
                          type="button"
                          disabled={busyId === inv.inviteId}
                          onClick={() => handleRemoveInvite(inv)}
                          className="p-1.5 text-slate-500 hover:text-red-700 hover:bg-red-50 rounded cursor-pointer disabled:opacity-50"
                          title="លុបការអញ្ជើញ"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                  {invites.length === 0 && !isLoading && (
                    <tr>
                      <td colSpan={4} className="px-4 py-8 text-center text-slate-500">
                        មិនទាន់មានបញ្ជីអញ្ជើញជាមុននៅឡើយទេ។
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 3: LOGIN AUDIT LOGS */}
      {activeTab === 'logs' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-4 py-3 font-semibold">កាលបរិច្ឆេទ និងម៉ោង</th>
                  <th className="px-4 py-3 font-semibold">អ្នកប្រើប្រាស់</th>
                  <th className="px-4 py-3 font-semibold">តួនាទី</th>
                  <th className="px-4 py-3 font-semibold">ច្រកចូល</th>
                  <th className="px-4 py-3 font-semibold">សកម្មភាព</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {logs.map((log) => (
                  <tr key={log.logId} className="hover:bg-slate-50/70">
                    <td className="px-4 py-3 text-slate-600 whitespace-nowrap">
                      {formatDateTime(log.createdAt)}
                    </td>
                    <td className="px-4 py-3">
                      <p className="font-semibold text-slate-900">{log.displayName}</p>
                      <p className="text-slate-500">{log.email}</p>
                    </td>
                    <td className="px-4 py-3 text-slate-700">{getRoleLabelKm(log.role)}</td>
                    <td className="px-4 py-3 text-slate-600">
                      {log.portalMode === 'principal' ? 'គណៈគ្រប់គ្រង / នាយក' : 'គ្រូបង្រៀន'}
                    </td>
                    <td className="px-4 py-3">
                      <span
                        className={`inline-block px-2 py-0.5 rounded font-medium ${
                          log.action === 'login'
                            ? 'bg-emerald-50 text-emerald-800'
                            : 'bg-slate-100 text-slate-700'
                        }`}
                      >
                        {log.action === 'login' ? 'ចូលប្រព័ន្ធ (Login)' : 'ចាកចេញ (Logout)'}
                      </span>
                    </td>
                  </tr>
                ))}
                {logs.length === 0 && !isLoading && (
                  <tr>
                    <td colSpan={5} className="px-4 py-8 text-center text-slate-500">
                      មិនទាន់មានប្រវត្តិចូលប្រើប្រាស់ទេ។
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Edit User Modal */}
      {editingUser && (
        <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-center justify-between border-b border-slate-200 pb-3">
              <h3 className="text-base font-bold text-slate-900">កែសម្រួលគណនី និងសិទ្ធិ</h3>
              <button
                type="button"
                onClick={() => setEditingUser(null)}
                className="p-1 text-slate-500 hover:text-slate-800 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form onSubmit={handleSaveEdit} className="space-y-3.5 text-xs">
              <p className="text-slate-500">{editingUser.email}</p>

              <div>
                <label className="block font-medium text-slate-700 mb-1">ឈ្មោះពេញ</label>
                <input
                  type="text"
                  required
                  maxLength={120}
                  value={editName}
                  onChange={(e) => setEditName(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">តួនាទី</label>
                  <select
                    value={editRole}
                    disabled={editingUser.uid === currentUser.uid}
                    onChange={(e) => setEditRole(e.target.value as UserRole)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white disabled:bg-slate-100"
                  >
                    {isAdmin && <option value="admin">អ្នកគ្រប់គ្រងប្រព័ន្ធ (នាយក)</option>}
                    <option value="principal">នាយកសាលា / គណៈគ្រប់គ្រង</option>
                    <option value="teacher">គ្រូបង្រៀន</option>
                    <option value="pending">រង់ចាំអនុម័ត</option>
                  </select>
                </div>

                <div>
                  <label className="block font-medium text-slate-700 mb-1">ស្ថានភាព</label>
                  <select
                    value={editStatus}
                    disabled={editingUser.uid === currentUser.uid}
                    onChange={(e) => setEditStatus(e.target.value as UserAccountStatus)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white disabled:bg-slate-100"
                  >
                    <option value="active">សកម្ម</option>
                    <option value="pending">រង់ចាំអនុម័ត</option>
                    <option value="suspended">បានផ្អាក</option>
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">ថ្នាក់ទទួលបន្ទុក</label>
                  <input
                    type="text"
                    maxLength={60}
                    value={editClass}
                    onChange={(e) => setEditClass(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                  />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">មុខវិជ្ជា / ផ្នែក</label>
                  <input
                    type="text"
                    maxLength={80}
                    value={editSubject}
                    onChange={(e) => setEditSubject(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                  />
                </div>
              </div>

              <div>
                <label className="block font-medium text-slate-700 mb-1">លេខទូរសព្ទ</label>
                <input
                  type="text"
                  maxLength={30}
                  value={editPhone}
                  onChange={(e) => setEditPhone(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-200">
                <button
                  type="button"
                  onClick={() => setEditingUser(null)}
                  className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  disabled={busyId === editingUser.uid}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer disabled:opacity-60"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>រក្សាទុកការកែប្រែ</span>
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Delete Confirmation Modal */}
      {confirmDeleteUser && (
        <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4">
          <div className="bg-white border border-slate-200 rounded-xl max-w-md w-full p-6 space-y-4">
            <h3 className="text-base font-bold text-slate-900">លុបគណនីអ្នកប្រើប្រាស់ចេញពីប្រព័ន្ធ?</h3>
            <p className="text-xs text-slate-600 leading-relaxed">
              តើអ្នកពិតជាចង់លុបគណនី «{confirmDeleteUser.displayName}» ({confirmDeleteUser.email})
              ចេញពីប្រព័ន្ធមែនទេ? អ្នកប្រើប្រាស់នេះនឹងមិនអាចចូលប្រព័ន្ធបានទេ រហូតដល់មានការអនុម័តជាថ្មី។
            </p>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setConfirmDeleteUser(null)}
                className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={busyId === confirmDeleteUser.uid}
                onClick={handleConfirmDelete}
                className="px-4 py-2 text-xs font-semibold text-white bg-red-700 hover:bg-red-800 rounded-lg cursor-pointer disabled:opacity-60"
              >
                បញ្ជាក់ការលុប
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
