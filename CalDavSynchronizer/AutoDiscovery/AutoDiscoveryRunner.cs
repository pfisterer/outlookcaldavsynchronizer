// This file is Part of CalDavSynchronizer (http://outlookcaldavsynchronizer.sourceforge.net/)
// Copyright (c) 2015 Gerhard Zehetbauer
// Copyright (c) 2015 Alexander Nimmervoll
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as
// published by the Free Software Foundation, either version 3 of the
// License, or (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
//
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <http://www.gnu.org/licenses/>.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using CalDavSynchronizer.Contracts;
using CalDavSynchronizer.DataAccess;
using CalDavSynchronizer.Implementation;
using CalDavSynchronizer.ProfileTypes;
using CalDavSynchronizer.ProfileTypes.ConcreteTypes;
using CalDavSynchronizer.Scheduling;
using CalDavSynchronizer.Ui.ConnectionTests;
using CalDavSynchronizer.Utilities;
using log4net;
using Microsoft.Office.Interop.Outlook;
using Newtonsoft.Json.Linq;
using Exception = System.Exception;

namespace CalDavSynchronizer.AutoDiscovery
{
    /// <summary>
    /// Keeps the synchronization profiles in step with the collections the server offers: new calendars, address books (and optionally task lists), own or shared, get an Outlook folder and a profile;
    /// renamed ones are renamed, removed ones lose their profile and, if auto discovery created the folder, the folder goes to Deleted Items. Profiles created by hand are never changed, nothing is deleted on the server.
    /// Must run on Outlook's UI thread (Outlook object model).
    /// </summary>
    public class AutoDiscoveryRunner
    {
        private static readonly ILog s_logger = LogManager.GetLogger(System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

        private readonly NameSpace _session;
        private readonly IOutlookAccountPasswordProvider _outlookAccountPasswordProvider;
        private readonly Func<Options[]> _loadOptions;
        private readonly Func<Options[], Options[], Task> _applyOptions;
        private readonly Func<GeneralOptions> _loadGeneralOptions;
        private readonly Func<bool> _canModifyProfiles;
        private readonly AutoDiscoveryStateDataAccess _stateDataAccess;
        private readonly IProfileTypeRegistry _profileTypeRegistry;
        private bool _isRunning;

        public AutoDiscoveryRunner(
            NameSpace session,
            IOutlookAccountPasswordProvider outlookAccountPasswordProvider,
            Func<Options[]> loadOptions,
            Func<Options[], Options[], Task> applyOptions,
            Func<GeneralOptions> loadGeneralOptions,
            Func<bool> canModifyProfiles,
            string stateFilePath,
            IProfileTypeRegistry profileTypeRegistry)
        {
            _session = session ?? throw new ArgumentNullException(nameof(session));
            _outlookAccountPasswordProvider = outlookAccountPasswordProvider ?? throw new ArgumentNullException(nameof(outlookAccountPasswordProvider));
            _loadOptions = loadOptions ?? throw new ArgumentNullException(nameof(loadOptions));
            _applyOptions = applyOptions ?? throw new ArgumentNullException(nameof(applyOptions));
            _loadGeneralOptions = loadGeneralOptions ?? throw new ArgumentNullException(nameof(loadGeneralOptions));
            _canModifyProfiles = canModifyProfiles ?? throw new ArgumentNullException(nameof(canModifyProfiles));
            _stateDataAccess = new AutoDiscoveryStateDataAccess(stateFilePath);
            _profileTypeRegistry = profileTypeRegistry ?? throw new ArgumentNullException(nameof(profileTypeRegistry));
        }

        public AutoDiscoveryConfiguration LoadConfiguration() => AutoDiscoveryConfiguration.Load();

        public async Task RunAsync()
        {
            if (_isRunning)
                return;
            _isRunning = true;
            try
            {
                await RunImplementationAsync();
            }
            catch (Exception x)
            {
                s_logger.Error("Auto discovery failed", x);
            }
            finally
            {
                _isRunning = false;
            }
        }

        private async Task RunImplementationAsync()
        {
            var configuration = LoadConfiguration();
            if (!configuration.IsUsable)
                return;

            if (!_canModifyProfiles())
            {
                s_logger.Info("Auto discovery skipped: options dialog is open");
                return;
            }

            var login = GetLogin(configuration);
            if (login == null)
                return;

            var state = _stateDataAccess.Load();
            var fingerprint = Fingerprint(configuration.ServerUrl, login.Item1, login.Item2);
            if (state.RejectedLoginFingerprint == fingerprint)
            {
                s_logger.Warn("Auto discovery skipped: the server rejected this login before; waiting for a changed password");
                return;
            }

            var generalOptions = _loadGeneralOptions();
            Dictionary<ResourceKind, IReadOnlyList<RemoteResource>> remote;
            try
            {
                remote = await ListServerResources(configuration, login.Item1, login.Item2, generalOptions);
            }
            catch (Exception x) when (IsUnauthorized(x))
            {
                s_logger.Error("Auto discovery: login rejected by the server, no further attempts until the password changes", x);
                state.RejectedLoginFingerprint = fingerprint;
                _stateDataAccess.Save(state);
                return;
            }

            state.RejectedLoginFingerprint = null;

            // The options dialog may have been opened while the server was queried.
            if (!_canModifyProfiles())
            {
                s_logger.Info("Auto discovery skipped: options dialog is open");
                return;
            }

            var oldOptions = _loadOptions();
            var optionsById = oldOptions.ToDictionary(o => o.Id);
            var stillManaged = state.Managed.Where(m => optionsById.ContainsKey(m.ProfileId)).ToList();
            var deletedByUser = state.Managed.Where(m => !optionsById.ContainsKey(m.ProfileId)).ToList();
            var managedIds = new HashSet<Guid>(stillManaged.Select(m => m.ProfileId));

            var input = new PlannerInput
            {
                Remote = remote.ToDictionary(p => p.Key, p => p.Value),
                Managed = stillManaged.Select(m => ToManagedProfile(m, optionsById[m.ProfileId])).ToArray(),
                DeletedByUser = deletedByUser.Select(m => new ManagedProfile { ProfileId = m.ProfileId, Kind = m.Kind, Url = m.Url, Name = m.FolderName }).ToArray(),
                Unmanaged = oldOptions.Where(o => !managedIds.Contains(o.Id)).Select(o => new UnmanagedProfile { ProfileId = o.Id, Url = o.CalenderUrl, UserName = o.UserName, Name = o.Name }).ToArray(),
                State = state.ToPlannerState(),
                Options = configuration.ToPlannerOptions(login.Item1)
            };

            var plan = AutoDiscoveryPlanner.Plan(input);
            foreach (var warning in plan.Warnings)
                s_logger.Warn("Auto discovery: " + warning);

            var newOptions = oldOptions.Select(o => o).ToList();
            var entries = state.Managed.ToDictionary(m => m.ProfileId);
            var changed = false;

            foreach (var action in plan.Actions)
            {
                try
                {
                    s_logger.Info("Auto discovery: " + action);
                    changed |= Execute(action, configuration, login, newOptions, entries);
                }
                catch (Exception x)
                {
                    s_logger.Error("Auto discovery: action failed: " + action, x);
                }
            }

            changed |= UpdateLoginAndFolders(configuration, login, newOptions, entries);

            state.Managed = entries.Values.ToList();
            state.SetPlannerState(plan.State);
            state.LastSuccessfulRun = DateTime.UtcNow;

            if (changed)
                await _applyOptions(oldOptions, newOptions.ToArray());

            _stateDataAccess.Save(state);
        }

        private bool Execute(PlannedAction action, AutoDiscoveryConfiguration configuration, Tuple<string, SecureString> login, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            switch (action.Type)
            {
                case ActionType.Create:
                    return Create(action.Remote, configuration, login, options, entries);
                case ActionType.Adopt:
                    entries[action.Unmanaged.ProfileId] = new ManagedProfileEntry
                    {
                        ProfileId = action.Unmanaged.ProfileId,
                        Kind = action.Kind,
                        Url = action.Remote.Url,
                        ReadOnly = action.Remote.ReadOnly,
                        FolderCreated = false
                    };
                    return false;
                case ActionType.Rename:
                    return Rename(action, configuration, options, entries);
                case ActionType.ChangeAccess:
                    return ChangeAccess(action, options, entries);
                case ActionType.Remove:
                    return Remove(action.Managed, options, entries);
                case ActionType.Forget:
                    entries.Remove(action.Managed.ProfileId);
                    return false;
                case ActionType.RemoveUnmanaged:
                    return RemoveUnmanaged(action.Unmanaged, options);
                default:
                    return false;
            }
        }

        private bool Create(RemoteResource remote, AutoDiscoveryConfiguration configuration, Tuple<string, SecureString> login, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            var profileType = ChooseProfileType(configuration.ServerUrl);
            var data = profileType.CreateOptions();
            data.Name = remote.Name;
            data.CalenderUrl = remote.Url;
            data.UserName = login.Item1;
            data.UseAccountPassword = false;
            data.Password = login.Item2;
            data.SynchronizationIntervalInMinutes = configuration.SynchronizationIntervalMinutes;
            data.SynchronizationMode = remote.ReadOnly ? SynchronizationMode.ReplicateServerIntoOutlook : SynchronizationMode.MergeInBothDirections;
            if (configuration.DaysToSynchronizeInThePast.HasValue)
                data.DaysToSynchronizeInThePast = configuration.DaysToSynchronizeInThePast.Value;
            if (configuration.DaysToSynchronizeInTheFuture.HasValue)
                data.DaysToSynchronizeInTheFuture = configuration.DaysToSynchronizeInTheFuture.Value;

            switch (remote.Kind)
            {
                case ResourceKind.Calendar:
                    var eventMapping = profileType.CreateEventMappingConfiguration();
                    if (remote.Shared && remote.CanCreate)
                        eventMapping.OrganizerAsDelegate = true;
                    if (remote.Shared && !configuration.RemindersForShared)
                        eventMapping.MapReminder = ReminderMapping.@false;
                    data.MappingConfiguration = eventMapping;
                    data.EmailAddress = !string.IsNullOrEmpty(remote.OwnerEmail) ? remote.OwnerEmail : AccountEmailOrNull(configuration);
                    break;
                case ResourceKind.AddressBook:
                    data.MappingConfiguration = profileType.CreateContactMappingConfiguration();
                    break;
                case ResourceKind.TaskList:
                    data.MappingConfiguration = profileType.CreateTaskMappingConfiguration();
                    break;
            }

            var folderName = remote.Name + configuration.FolderSuffix;
            bool created;
            var folder = CreateOrReuseFolder(remote.Kind, folderName, options, out created);
            try
            {
                data.OutlookFolderEntryId = folder.EntryID;
                data.OutlookFolderStoreId = folder.StoreID;
                folderName = folder.Name;
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
            }

            options.Add(data);
            entries[data.Id] = new ManagedProfileEntry
            {
                ProfileId = data.Id,
                Kind = remote.Kind,
                Url = remote.Url,
                ReadOnly = remote.ReadOnly,
                FolderCreated = created,
                FolderName = folderName
            };
            return true;
        }

        private bool Rename(PlannedAction action, AutoDiscoveryConfiguration configuration, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            var profile = options.FirstOrDefault(o => o.Id == action.Managed.ProfileId);
            if (profile == null)
                return false;
            profile.Name = action.Remote.Name;

            ManagedProfileEntry entry;
            if (entries.TryGetValue(profile.Id, out entry) && entry.FolderCreated)
            {
                var folder = TryGetFolder(profile);
                if (folder != null)
                {
                    try
                    {
                        // Only while the folder still has the name auto discovery gave it; a name chosen by the user stays.
                        if (folder.Name == entry.FolderName)
                        {
                            var newName = UniqueName(folder.Parent as Folder, action.Remote.Name + configuration.FolderSuffix, folder.EntryID);
                            folder.Name = newName;
                            entry.FolderName = newName;
                        }
                    }
                    finally
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
                    }
                }
            }

            return true;
        }

        private bool ChangeAccess(PlannedAction action, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            var profile = options.FirstOrDefault(o => o.Id == action.Managed.ProfileId);
            ManagedProfileEntry entry;
            if (profile == null || !entries.TryGetValue(profile.Id, out entry))
                return false;

            entry.ReadOnly = action.Remote.ReadOnly;
            // Only switch between the two modes auto discovery uses; a mode the user chose stays.
            if (action.Remote.ReadOnly && profile.SynchronizationMode == SynchronizationMode.MergeInBothDirections)
            {
                profile.SynchronizationMode = SynchronizationMode.ReplicateServerIntoOutlook;
                return true;
            }

            if (!action.Remote.ReadOnly && profile.SynchronizationMode == SynchronizationMode.ReplicateServerIntoOutlook)
            {
                profile.SynchronizationMode = SynchronizationMode.MergeInBothDirections;
                return true;
            }

            return false;
        }

        private bool Remove(ManagedProfile managed, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            var profile = options.FirstOrDefault(o => o.Id == managed.ProfileId);
            ManagedProfileEntry entry;
            entries.TryGetValue(managed.ProfileId, out entry);
            entries.Remove(managed.ProfileId);
            if (profile == null)
                return false;

            options.Remove(profile);

            // Another profile may still use the folder (e.g. a calendar and a task profile do not, but a duplicate might); then it stays.
            var folderStillUsed = options.Any(o => o.OutlookFolderEntryId == profile.OutlookFolderEntryId);
            if (entry != null && entry.FolderCreated && !folderStillUsed)
            {
                var folder = TryGetFolder(profile);
                if (folder != null)
                {
                    try
                    {
                        // Delete() moves the folder to Deleted Items, so the user can still get it back.
                        folder.Delete();
                    }
                    catch (Exception x)
                    {
                        s_logger.Warn($"Auto discovery: could not move folder of profile '{profile.Name}' to Deleted Items", x);
                    }
                    finally
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
                    }
                }
            }

            return true;
        }

        /// <summary>Keeps the login of managed profiles in step with the credential source and re-creates folders the user deleted.</summary>
        private bool UpdateLoginAndFolders(AutoDiscoveryConfiguration configuration, Tuple<string, SecureString> login, List<Options> options, Dictionary<Guid, ManagedProfileEntry> entries)
        {
            var changed = false;
            var password = SecureStringUtility.ToUnsecureString(login.Item2);
            foreach (var entry in entries.Values)
            {
                var profile = options.FirstOrDefault(o => o.Id == entry.ProfileId);
                if (profile == null)
                    continue;

                if (!profile.UseAccountPassword && (profile.UserName != login.Item1 || SecureStringUtility.ToUnsecureString(profile.Password) != password))
                {
                    profile.UserName = login.Item1;
                    profile.Password = login.Item2;
                    changed = true;
                }

                if (entry.FolderCreated)
                {
                    var folder = TryGetFolder(profile);
                    if (folder != null)
                    {
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
                    }
                    else
                    {
                        bool created;
                        var newFolder = CreateOrReuseFolder(entry.Kind, (entry.FolderName ?? profile.Name), options, out created);
                        try
                        {
                            s_logger.Info($"Auto discovery: folder of profile '{profile.Name}' was deleted, assigning folder '{newFolder.Name}'");
                            profile.OutlookFolderEntryId = newFolder.EntryID;
                            profile.OutlookFolderStoreId = newFolder.StoreID;
                            entry.FolderName = newFolder.Name;
                            entry.FolderCreated = created;
                            changed = true;
                        }
                        finally
                        {
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(newFolder);
                        }
                    }
                }
            }

            return changed;
        }

        private Folder CreateOrReuseFolder(ResourceKind kind, string name, List<Options> options, out bool created)
        {
            var parent = (Folder) _session.GetDefaultFolder(DefaultFolderOf(kind));
            try
            {
                var usedFolderIds = new HashSet<string>(options.Select(o => o.OutlookFolderEntryId).Where(id => !string.IsNullOrEmpty(id)));
                var existing = FindChild(parent, name);
                if (existing != null)
                {
                    if (!usedFolderIds.Contains(existing.EntryID) && existing.DefaultItemType == ItemTypeOf(kind))
                    {
                        // A folder of the right type that no profile uses (e.g. left over after the state file was lost); it may hold the user's own items, so it is never removed later.
                        created = false;
                        return existing;
                    }

                    System.Runtime.InteropServices.Marshal.ReleaseComObject(existing);
                }

                var folder = (Folder) parent.Folders.Add(UniqueName(parent, name, null), DefaultFolderOf(kind));
                if (kind == ResourceKind.AddressBook)
                {
                    try
                    {
                        folder.ShowAsOutlookAB = true;
                    }
                    catch (Exception x)
                    {
                        s_logger.Warn("Auto discovery: could not show contact folder as Outlook address book", x);
                    }
                }

                created = true;
                return folder;
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(parent);
            }
        }

        private static Folder FindChild(Folder parent, string name)
        {
            var folders = parent.Folders;
            try
            {
                foreach (Folder child in folders)
                {
                    if (string.Equals(child.Name, name, StringComparison.CurrentCultureIgnoreCase))
                        return child;
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(child);
                }

                return null;
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(folders);
            }
        }

        private static string UniqueName(Folder parent, string name, string ownEntryId)
        {
            if (parent == null)
                return name;
            var taken = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
            var folders = parent.Folders;
            try
            {
                foreach (Folder child in folders)
                {
                    if (child.EntryID != ownEntryId)
                        taken.Add(child.Name);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(child);
                }
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(folders);
            }

            if (!taken.Contains(name))
                return name;
            for (var i = 2;; i++)
            {
                var candidate = $"{name} ({i})";
                if (!taken.Contains(candidate))
                    return candidate;
            }
        }

        /// <summary>
        /// Removes a hand-made profile. Its folder moves to Deleted Items only if it is a calendar, contact or task folder that no other profile uses, is not a default folder of its store and holds no folder another profile uses; otherwise it stays as it is.
        /// </summary>
        private bool RemoveUnmanaged(UnmanagedProfile unmanaged, List<Options> options)
        {
            var profile = options.FirstOrDefault(o => o.Id == unmanaged.ProfileId);
            if (profile == null)
                return false;

            options.Remove(profile);

            if (options.Any(o => o.OutlookFolderEntryId == profile.OutlookFolderEntryId))
                return true;

            var folder = TryGetFolder(profile);
            if (folder == null)
                return true;

            try
            {
                string reason;
                if (MayTrashFolder(folder, options, out reason))
                {
                    s_logger.Info($"Auto discovery: moving folder '{folder.FolderPath}' of removed profile '{profile.Name}' to Deleted Items");
                    folder.Delete();
                }
                else
                {
                    s_logger.Info($"Auto discovery: folder '{folder.FolderPath}' of removed profile '{profile.Name}' kept ({reason})");
                }
            }
            catch (Exception x)
            {
                s_logger.Warn($"Auto discovery: could not move folder of profile '{profile.Name}' to Deleted Items", x);
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
            }

            return true;
        }

        private bool MayTrashFolder(Folder folder, List<Options> remainingProfiles, out string reason)
        {
            var itemType = folder.DefaultItemType;
            if (itemType != OlItemType.olAppointmentItem && itemType != OlItemType.olContactItem && itemType != OlItemType.olTaskItem)
            {
                reason = "not a calendar, contact or task folder";
                return false;
            }

            var store = folder.Store;
            try
            {
                foreach (var defaultFolder in new[] { OlDefaultFolders.olFolderCalendar, OlDefaultFolders.olFolderContacts, OlDefaultFolders.olFolderTasks, OlDefaultFolders.olFolderInbox, OlDefaultFolders.olFolderNotes, OlDefaultFolders.olFolderJournal })
                {
                    Folder candidate = null;
                    try
                    {
                        candidate = (Folder) store.GetDefaultFolder(defaultFolder);
                        if (_session.CompareEntryIDs(candidate.EntryID, folder.EntryID))
                        {
                            reason = "default folder";
                            return false;
                        }
                    }
                    catch (Exception)
                    {
                        // The store may not have this default folder (e.g. a PST without journal).
                    }
                    finally
                    {
                        if (candidate != null)
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(candidate);
                    }
                }
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(store);
            }

            var path = folder.FolderPath + "\\";
            foreach (var other in remainingProfiles)
            {
                var otherFolder = TryGetFolder(other);
                if (otherFolder == null)
                    continue;
                try
                {
                    if (otherFolder.FolderPath.StartsWith(path, StringComparison.OrdinalIgnoreCase))
                    {
                        reason = $"contains the folder of profile '{other.Name}'";
                        return false;
                    }
                }
                finally
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(otherFolder);
                }
            }

            reason = null;
            return true;
        }

        private Folder TryGetFolder(Options profile)
        {
            if (string.IsNullOrEmpty(profile.OutlookFolderEntryId))
                return null;
            try
            {
                var folder = (Folder) _session.GetFolderFromID(profile.OutlookFolderEntryId, profile.OutlookFolderStoreId);
                if (IsInDeletedItems(folder))
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(folder);
                    return null;
                }

                return folder;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private bool IsInDeletedItems(Folder folder)
        {
            try
            {
                var deletedItems = (Folder) folder.Store.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems);
                try
                {
                    return folder.FolderPath.StartsWith(deletedItems.FolderPath + "\\", StringComparison.OrdinalIgnoreCase);
                }
                finally
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(deletedItems);
                }
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static OlDefaultFolders DefaultFolderOf(ResourceKind kind)
        {
            switch (kind)
            {
                case ResourceKind.AddressBook:
                    return OlDefaultFolders.olFolderContacts;
                case ResourceKind.TaskList:
                    return OlDefaultFolders.olFolderTasks;
                default:
                    return OlDefaultFolders.olFolderCalendar;
            }
        }

        private static OlItemType ItemTypeOf(ResourceKind kind)
        {
            switch (kind)
            {
                case ResourceKind.AddressBook:
                    return OlItemType.olContactItem;
                case ResourceKind.TaskList:
                    return OlItemType.olTaskItem;
                default:
                    return OlItemType.olAppointmentItem;
            }
        }

        private IProfileType ChooseProfileType(string serverUrl)
        {
            var wanted = serverUrl.IndexOf("remote.php/dav", StringComparison.OrdinalIgnoreCase) >= 0 ? typeof(NextcloudProfile) : typeof(GenericProfile);
            return _profileTypeRegistry.AllTypes.FirstOrDefault(t => t.GetType() == wanted) ?? _profileTypeRegistry.AllTypes.First(t => t is GenericProfile);
        }

        private ManagedProfile ToManagedProfile(ManagedProfileEntry entry, Options profile)
        {
            return new ManagedProfile
            {
                ProfileId = entry.ProfileId,
                Kind = entry.Kind,
                Url = entry.Url,
                Name = profile.Name,
                ReadOnly = entry.ReadOnly,
                FolderCreated = entry.FolderCreated
            };
        }

        private string AccountEmailOrNull(AutoDiscoveryConfiguration configuration)
        {
            try
            {
                return _outlookAccountPasswordProvider.GetAccountServerSettings(configuration.OutlookAccount)?.EmailAddress;
            }
            catch (Exception x)
            {
                s_logger.Warn("Auto discovery: could not read Outlook account settings", x);
                return null;
            }
        }

        /// <summary>User name and password, or null if none is available (logged).</summary>
        private Tuple<string, SecureString> GetLogin(AutoDiscoveryConfiguration configuration)
        {
            try
            {
                if (configuration.CredentialSource == CredentialSource.File)
                {
                    if (string.IsNullOrEmpty(configuration.CredentialFile) || !File.Exists(configuration.CredentialFile))
                    {
                        s_logger.Warn($"Auto discovery: credential file '{configuration.CredentialFile}' not found");
                        return null;
                    }

                    var json = JObject.Parse(File.ReadAllText(configuration.CredentialFile, Encoding.UTF8));
                    var userName = json.SelectToken(configuration.CredentialUserNamePath)?.ToString();
                    var password = json.SelectToken(configuration.CredentialPasswordPath)?.ToString();
                    if (string.IsNullOrEmpty(userName) || string.IsNullOrEmpty(password))
                    {
                        s_logger.Warn("Auto discovery: credential file has no user name or password at the configured paths");
                        return null;
                    }

                    return Tuple.Create(userName, SecureStringUtility.ToSecureString(password));
                }
                else
                {
                    var settings = _outlookAccountPasswordProvider.GetAccountServerSettings(configuration.OutlookAccount);
                    var userName = !string.IsNullOrEmpty(configuration.UserName) ? configuration.UserName : settings?.UserName;
                    var password = _outlookAccountPasswordProvider.GetPassword(configuration.OutlookAccount);
                    if (string.IsNullOrEmpty(userName) || password == null || password.Length == 0)
                    {
                        s_logger.Warn("Auto discovery: no user name or password from the Outlook account");
                        return null;
                    }

                    return Tuple.Create(userName, password);
                }
            }
            catch (Exception x)
            {
                s_logger.Error("Auto discovery: could not read the login", x);
                return null;
            }
        }

        private static async Task<Dictionary<ResourceKind, IReadOnlyList<RemoteResource>>> ListServerResources(AutoDiscoveryConfiguration configuration, string userName, SecureString password, GeneralOptions generalOptions)
        {
            var serverUrl = configuration.ServerUrl.Trim();
            if (!serverUrl.EndsWith("/"))
                serverUrl += "/";
            var serverUri = new Uri(serverUrl);
            var result = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>>();

            if (configuration.Calendars || configuration.TaskLists)
            {
                var calDav = new CalDavDataAccess(serverUri, CreateClient(serverUrl, userName, password, generalOptions));
                var resources = await calDav.GetUserResourcesIncludingCalendarProxies(false);
                result[ResourceKind.Calendar] = resources.CalendarResources.Select(c => new RemoteResource
                {
                    Kind = ResourceKind.Calendar,
                    Url = c.Uri.ToString(),
                    Name = c.Name,
                    Shared = c.OwnerProperties?.IsSharedCalendar ?? IsSharedBySlug(c.Uri.ToString()),
                    ReadOnly = !c.Privileges.HasFlag(AccessPrivileges.Modify),
                    CanCreate = c.Privileges.HasFlag(AccessPrivileges.Create),
                    OwnerEmail = c.OwnerProperties?.CalendarOwnerEmail
                }).ToArray();
                result[ResourceKind.TaskList] = resources.TaskListResources.Select(t => new RemoteResource
                {
                    Kind = ResourceKind.TaskList,
                    Url = t.Id,
                    Name = t.Name,
                    Shared = IsSharedBySlug(t.Id),
                    ReadOnly = !t.Privileges.HasFlag(AccessPrivileges.Modify),
                    CanCreate = t.Privileges.HasFlag(AccessPrivileges.Create)
                }).ToArray();
            }

            if (configuration.AddressBooks)
            {
                var cardDav = new CardDavDataAccess(serverUri, CreateClient(serverUrl, userName, password, generalOptions), string.Empty, contentType => true);
                var addressBooks = await cardDav.GetUserAddressBooksNoThrow(false);
                result[ResourceKind.AddressBook] = addressBooks.Select(a => new RemoteResource
                {
                    Kind = ResourceKind.AddressBook,
                    Url = a.Uri.ToString(),
                    Name = a.Name,
                    Shared = IsSharedBySlug(a.Uri.ToString()),
                    ReadOnly = !a.Privileges.HasFlag(AccessPrivileges.Modify),
                    CanCreate = a.Privileges.HasFlag(AccessPrivileges.Create)
                }).ToArray();
            }

            return result;
        }

        // Nextcloud names collections shared with the user "<name>_shared_by_<owner>".
        private static bool IsSharedBySlug(string url) => AutoDiscoveryPlanner.SlugOf(url).IndexOf("_shared_by_", StringComparison.OrdinalIgnoreCase) >= 0;

        private static IWebDavClient CreateClient(string serverUrl, string userName, SecureString password, GeneralOptions generalOptions)
        {
            return SynchronizerFactory.CreateWebDavClient(
                userName,
                password,
                serverUrl,
                generalOptions.CalDavConnectTimeout,
                ServerAdapterType.WebDavHttpClientBased,
                false,
                true,
                true,
                new ProxyOptions { ProxyUseDefault = true },
                generalOptions.EnableClientCertificate,
                generalOptions.AcceptInvalidCharsInServerResponse);
        }

        private static bool IsUnauthorized(Exception x)
        {
            for (var e = x; e != null; e = e.InnerException)
            {
                var webDav = e as WebDavClientException;
                if (webDav != null && webDav.StatusCode == HttpStatusCode.Unauthorized)
                    return true;
                if (e.Message.Contains("401"))
                    return true;
            }

            return false;
        }

        private static string Fingerprint(string serverUrl, string userName, SecureString password)
        {
            using (var sha = SHA256.Create())
            {
                var bytes = Encoding.UTF8.GetBytes(serverUrl + "\n" + userName + "\n" + SecureStringUtility.ToUnsecureString(password));
                return Convert.ToBase64String(sha.ComputeHash(bytes));
            }
        }
    }
}
