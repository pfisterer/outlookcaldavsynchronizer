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
using System.Linq;
using System.Text.RegularExpressions;

namespace CalDavSynchronizer.AutoDiscovery
{
    public enum ResourceKind
    {
        Calendar,
        AddressBook,
        TaskList
    }

    /// <summary>A collection the server currently offers to the user.</summary>
    public class RemoteResource
    {
        public ResourceKind Kind { get; set; }
        public string Url { get; set; }
        public string Name { get; set; }
        public bool Shared { get; set; }
        public bool ReadOnly { get; set; }
        public bool CanCreate { get; set; }
        public string OwnerEmail { get; set; }

        /// <summary>Last path segment of the URL, e.g. "personal" or "contact_birthdays".</summary>
        public string Slug => AutoDiscoveryPlanner.SlugOf(Url);
    }

    /// <summary>A synchronization profile created (or taken over) by auto discovery.</summary>
    public class ManagedProfile
    {
        public Guid ProfileId { get; set; }
        public ResourceKind Kind { get; set; }
        public string Url { get; set; }

        /// <summary>Name the profile currently has.</summary>
        public string Name { get; set; }

        public bool ReadOnly { get; set; }

        /// <summary>True if auto discovery created the Outlook folder; only then it may rename or remove the folder.</summary>
        public bool FolderCreated { get; set; }
    }

    /// <summary>A profile the user created by hand. It is never changed, but taken over when it points to a discovered collection.</summary>
    public class UnmanagedProfile
    {
        public Guid ProfileId { get; set; }
        public string Url { get; set; }
        public string UserName { get; set; }
        public string Name { get; set; }
    }

    public class KindOptions
    {
        public bool Enabled { get; set; } = true;
        public bool IncludeShared { get; set; } = true;
        public IReadOnlyList<string> Exclude { get; set; } = new string[0];
    }

    public class PlannerOptions
    {
        public KindOptions Calendars { get; set; } = new KindOptions();
        public KindOptions AddressBooks { get; set; } = new KindOptions();
        public KindOptions TaskLists { get; set; } = new KindOptions { Enabled = false };

        /// <summary>A managed profile is removed only after its collection was missing from this many consecutive successful listings.</summary>
        public int RemoveAfterMissing { get; set; } = 2;

        public string UserName { get; set; }

        /// <summary>Only profiles auto discovery manages are kept: a hand-made profile for an offered collection is taken over whatever its user name, every other hand-made profile is removed.</summary>
        public bool ManagedProfilesOnly { get; set; }

        public KindOptions For(ResourceKind kind)
        {
            switch (kind)
            {
                case ResourceKind.Calendar:
                    return Calendars;
                case ResourceKind.AddressBook:
                    return AddressBooks;
                default:
                    return TaskLists;
            }
        }
    }

    public enum ActionType
    {
        Create,
        Adopt,
        Rename,
        ChangeAccess,
        Remove,
        Forget,

        /// <summary>Remove a hand-made profile (only with <see cref="PlannerOptions.ManagedProfilesOnly"/>).</summary>
        RemoveUnmanaged
    }

    public class PlannedAction
    {
        public ActionType Type { get; set; }
        public ResourceKind Kind { get; set; }
        public RemoteResource Remote { get; set; }
        public ManagedProfile Managed { get; set; }
        public UnmanagedProfile Unmanaged { get; set; }
        public string Reason { get; set; }

        public override string ToString()
        {
            var name = Remote?.Name ?? Managed?.Name ?? Unmanaged?.Name;
            var url = Remote?.Url ?? Managed?.Url ?? Unmanaged?.Url;
            return $"{Type} {Kind} '{name}' <{url}>{(Reason != null ? " (" + Reason + ")" : "")}";
        }
    }

    public class PlannerInput
    {
        /// <summary>Server listing per kind; a missing key or null value means the listing failed and nothing of that kind is touched.</summary>
        public IDictionary<ResourceKind, IReadOnlyList<RemoteResource>> Remote { get; set; } = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>>();

        /// <summary>Profiles auto discovery manages, as recorded in its state, that still exist in the profile list.</summary>
        public IReadOnlyList<ManagedProfile> Managed { get; set; } = new ManagedProfile[0];

        /// <summary>Profiles auto discovery recorded as managed that the user deleted in the options dialog since the last run.</summary>
        public IReadOnlyList<ManagedProfile> DeletedByUser { get; set; } = new ManagedProfile[0];

        public IReadOnlyList<UnmanagedProfile> Unmanaged { get; set; } = new UnmanagedProfile[0];

        public PlannerState State { get; set; } = new PlannerState();
        public PlannerOptions Options { get; set; } = new PlannerOptions();
    }

    public class PlannerState
    {
        /// <summary>Key (kind and normalized URL, see <see cref="AutoDiscoveryPlanner.Key"/>) -> number of consecutive successful listings the collection was missing from.</summary>
        public Dictionary<string, int> Missing { get; set; } = new Dictionary<string, int>();

        /// <summary>Keys of collections whose profile the user deleted; they are not created again while the server still offers them.</summary>
        public HashSet<string> Dismissed { get; set; } = new HashSet<string>();
    }

    public class PlannerResult
    {
        public List<PlannedAction> Actions { get; } = new List<PlannedAction>();
        public List<string> Warnings { get; } = new List<string>();
        public PlannerState State { get; set; }
    }

    /// <summary>
    /// Compares what the server offers with the profiles auto discovery manages and returns the actions to take.
    /// No Outlook or network access here, so every safety rule can be unit tested. Same rules as the Thunderbird add-on DAV Autosync:
    /// nothing is removed when a listing failed, a profile is removed only after its collection was missing from RemoveAfterMissing consecutive successful listings,
    /// nothing is removed when the server suddenly reports no collections at all, and removing never deletes anything on the server.
    /// </summary>
    public static class AutoDiscoveryPlanner
    {
        public static PlannerResult Plan(PlannerInput input)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            var options = input.Options ?? new PlannerOptions();
            var removeAfterMissing = Math.Max(1, options.RemoveAfterMissing);
            var missing = new Dictionary<string, int>(input.State?.Missing ?? new Dictionary<string, int>());
            var dismissed = new HashSet<string>(input.State?.Dismissed ?? new HashSet<string>());
            var result = new PlannerResult();

            // Profiles the user deleted: remember the collection, so it is not created again behind the user's back.
            foreach (var deleted in input.DeletedByUser ?? new ManagedProfile[0])
            {
                dismissed.Add(Key(deleted.Kind, deleted.Url));
                result.Actions.Add(new PlannedAction { Type = ActionType.Forget, Kind = deleted.Kind, Managed = deleted, Reason = "deleted by user" });
            }

            var adoptedProfiles = new HashSet<Guid>();
            var allListingsAvailable = true;
            var anythingOffered = false;

            foreach (ResourceKind kind in Enum.GetValues(typeof(ResourceKind)))
            {
                var kindOptions = options.For(kind);
                var managedOfKind = (input.Managed ?? new ManagedProfile[0]).Where(m => m.Kind == kind).ToList();

                if (!kindOptions.Enabled)
                    continue;

                IReadOnlyList<RemoteResource> remoteList;
                if (input.Remote == null || !input.Remote.TryGetValue(kind, out remoteList) || remoteList == null)
                {
                    result.Warnings.Add($"{kind}: listing not available, nothing changed");
                    allListingsAvailable = false;
                    continue;
                }

                var offered = new Dictionary<string, RemoteResource>();
                foreach (var remote in remoteList)
                {
                    var key = Key(kind, remote.Url);
                    if (!offered.ContainsKey(key))
                        offered[key] = remote;
                }

                if (offered.Count > 0)
                    anythingOffered = true;

                var wanted = offered.Where(p => Accept(p.Value, kindOptions)).ToDictionary(p => p.Key, p => p.Value);

                // Group managed profiles by URL; more than one per URL is a duplicate from an interrupted earlier run.
                var managedByUrl = new Dictionary<string, List<ManagedProfile>>();
                foreach (var managed in managedOfKind)
                {
                    var key = Key(kind, managed.Url);
                    if (!managedByUrl.ContainsKey(key))
                        managedByUrl[key] = new List<ManagedProfile>();
                    managedByUrl[key].Add(managed);
                }

                foreach (var pair in managedByUrl)
                {
                    foreach (var duplicate in pair.Value.Skip(1))
                        result.Actions.Add(new PlannedAction { Type = ActionType.Remove, Kind = kind, Managed = duplicate, Reason = "duplicate" });

                    var managed = pair.Value[0];
                    RemoteResource remote;
                    if (wanted.TryGetValue(pair.Key, out remote))
                    {
                        missing.Remove(pair.Key);
                        if (!string.IsNullOrEmpty(remote.Name) && remote.Name != managed.Name)
                            result.Actions.Add(new PlannedAction { Type = ActionType.Rename, Kind = kind, Managed = managed, Remote = remote });
                        if (remote.ReadOnly != managed.ReadOnly)
                            result.Actions.Add(new PlannedAction { Type = ActionType.ChangeAccess, Kind = kind, Managed = managed, Remote = remote });
                    }
                }

                // Removals, guarded: an empty server list while profiles are managed looks like a server or permission problem, not like "everything was deleted".
                var vanished = managedByUrl.Keys.Where(k => !wanted.ContainsKey(k)).ToList();
                if (vanished.Count > 0 && offered.Count == 0)
                {
                    result.Warnings.Add($"{kind}: server reports no collections at all, {vanished.Count} profile(s) kept");
                }
                else
                {
                    foreach (var key in vanished)
                    {
                        var managed = managedByUrl[key][0];
                        // A collection that is still offered but now excluded by the configuration is removed right away; only collections gone from the server wait for further listings.
                        if (offered.ContainsKey(key))
                        {
                            missing.Remove(key);
                            result.Actions.Add(new PlannedAction { Type = ActionType.Remove, Kind = kind, Managed = managed, Reason = "excluded by configuration" });
                            continue;
                        }

                        int count;
                        missing.TryGetValue(key, out count);
                        count++;
                        if (count >= removeAfterMissing)
                        {
                            missing.Remove(key);
                            result.Actions.Add(new PlannedAction { Type = ActionType.Remove, Kind = kind, Managed = managed, Reason = "gone from server" });
                        }
                        else
                        {
                            missing[key] = count;
                            result.Warnings.Add($"{kind} '{managed.Name}': missing on the server ({count} of {removeAfterMissing}), removal deferred");
                        }
                    }
                }

                foreach (var pair in wanted)
                {
                    if (managedByUrl.ContainsKey(pair.Key) || dismissed.Contains(pair.Key))
                        continue;

                    // Take over a profile the user set up by hand for the same collection and account instead of creating a second one.
                    var existing = (input.Unmanaged ?? new UnmanagedProfile[0]).FirstOrDefault(u =>
                        !adoptedProfiles.Contains(u.ProfileId) &&
                        AdoptionKey(kind, u.Url) == AdoptionKey(kind, pair.Value.Url) &&
                        (options.ManagedProfilesOnly || string.IsNullOrEmpty(options.UserName) || string.IsNullOrEmpty(u.UserName) || string.Equals(u.UserName, options.UserName, StringComparison.OrdinalIgnoreCase)));

                    if (existing != null)
                    {
                        adoptedProfiles.Add(existing.ProfileId);
                        result.Actions.Add(new PlannedAction { Type = ActionType.Adopt, Kind = kind, Remote = pair.Value, Unmanaged = existing });
                    }
                    else
                    {
                        result.Actions.Add(new PlannedAction { Type = ActionType.Create, Kind = kind, Remote = pair.Value });
                    }
                }

                // A dismissed collection that the server no longer offers may be shared again later; then it should come back.
                if (offered.Count > 0)
                {
                    var prefix = kind + "|";
                    foreach (var key in dismissed.Where(d => d.StartsWith(prefix, StringComparison.Ordinal) && !offered.ContainsKey(d)).ToList())
                        dismissed.Remove(key);
                }
            }

            // Only managed profiles wanted: remove every hand-made profile that was not taken over, but only after complete, non-empty listings, so a server problem never wipes the profile list.
            if (options.ManagedProfilesOnly)
            {
                var unmanaged = (input.Unmanaged ?? new UnmanagedProfile[0]).Where(u => !adoptedProfiles.Contains(u.ProfileId)).ToList();
                if (unmanaged.Count > 0)
                {
                    if (!allListingsAvailable)
                        result.Warnings.Add($"{unmanaged.Count} hand-made profile(s) kept, because not every listing succeeded");
                    else if (!anythingOffered)
                        result.Warnings.Add($"{unmanaged.Count} hand-made profile(s) kept, because the server reports no collections at all");
                    else
                        foreach (var profile in unmanaged)
                            result.Actions.Add(new PlannedAction { Type = ActionType.RemoveUnmanaged, Unmanaged = profile, Reason = "only managed profiles allowed" });
                }
            }

            // Forget counters for URLs that are no longer managed.
            var managedUrls = new HashSet<string>((input.Managed ?? new ManagedProfile[0]).Select(m => Key(m.Kind, m.Url)));
            foreach (var key in missing.Keys.Where(k => !managedUrls.Contains(k)).ToList())
                missing.Remove(key);

            result.State = new PlannerState { Missing = missing, Dismissed = dismissed };
            return result;
        }

        /// <summary>Identifies a collection per kind: Nextcloud lists a calendar that also holds tasks under the same URL as calendar and as task list.</summary>
        public static string Key(ResourceKind kind, string url)
        {
            return kind + "|" + NormalizeUrl(url);
        }

        private static readonly Regex PrincipalSegment = new Regex("/(calendars|addressbooks/users)/([^/]+)/", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>Like <see cref="Key"/>, but the principal segment after /calendars/ or /addressbooks/users/ is reduced to the part before '@' (lower case). Nextcloud serves the same collection under the login name and under its mail-address alias, and hand-made profiles often use the other form; only for taking over hand-made profiles, so another user's principal never matches.</summary>
        public static string AdoptionKey(ResourceKind kind, string url)
        {
            var normalized = NormalizeUrl(url);
            normalized = PrincipalSegment.Replace(normalized, m =>
            {
                var principal = m.Groups[2].Value;
                var at = principal.IndexOf('@');
                return "/" + m.Groups[1].Value.ToLowerInvariant() + "/" + (at > 0 ? principal.Substring(0, at) : principal).ToLowerInvariant() + "/";
            }, 1);
            return kind + "|" + normalized;
        }

        public static bool Accept(RemoteResource remote, KindOptions kindOptions)
        {
            if (remote.Shared && !kindOptions.IncludeShared)
                return false;
            if ((kindOptions.Exclude ?? new string[0]).Any(pattern => GlobMatch(pattern, remote.Slug) || GlobMatch(pattern, remote.Name)))
                return false;
            return true;
        }

        public static bool GlobMatch(string pattern, string text)
        {
            if (string.IsNullOrEmpty(pattern) || string.IsNullOrEmpty(text))
                return false;
            var regex = "^" + string.Join(".*", pattern.Split('*').Select(Regex.Escape)) + "$";
            return Regex.IsMatch(text, regex, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        /// <summary>Scheme and host lower case, path percent-decoded, trailing slash, no query or fragment.</summary>
        public static string NormalizeUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
                return string.Empty;

            Uri uri;
            if (!Uri.TryCreate(url.Trim(), UriKind.Absolute, out uri))
                return url.Trim();

            var path = Uri.UnescapeDataString(uri.AbsolutePath);
            if (!path.EndsWith("/"))
                path += "/";
            var port = uri.IsDefaultPort ? "" : ":" + uri.Port;
            return uri.Scheme.ToLowerInvariant() + "://" + uri.Host.ToLowerInvariant() + port + path;
        }

        public static string SlugOf(string url)
        {
            var normalized = NormalizeUrl(url).TrimEnd('/');
            var index = normalized.LastIndexOf('/');
            return index >= 0 ? normalized.Substring(index + 1) : normalized;
        }
    }
}
