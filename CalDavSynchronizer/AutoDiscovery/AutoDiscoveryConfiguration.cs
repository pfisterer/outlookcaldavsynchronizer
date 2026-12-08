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
using Microsoft.Win32;

namespace CalDavSynchronizer.AutoDiscovery
{
    public enum CredentialSource
    {
        /// <summary>User name and password from a JSON file (for example one per user on a file share).</summary>
        File,

        /// <summary>Password of the Outlook mail account; user name from UserName or the account's user name.</summary>
        OutlookAccount
    }

    /// <summary>
    /// Settings of automatic profile discovery. Read value by value from HKLM\SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery, then HKCU\SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery, then HKCU\Software\CalDavSynchronizer\AutoDiscovery; the first key that has a value wins, so group policy overrides the user.
    /// </summary>
    public class AutoDiscoveryConfiguration
    {
        public const string PolicyKeyPath = @"SOFTWARE\Policies\CalDavSynchronizer\AutoDiscovery";
        public const string UserKeyPath = @"Software\CalDavSynchronizer\AutoDiscovery";

        public bool Enabled { get; set; }

        /// <summary>DAV root of the server, e.g. https://cloud.example.org/remote.php/dav/</summary>
        public string ServerUrl { get; set; }

        public CredentialSource CredentialSource { get; set; } = CredentialSource.OutlookAccount;

        /// <summary>JSON file with the login; environment variables such as %USERNAME% are expanded.</summary>
        public string CredentialFile { get; set; }

        /// <summary>Dotted path of the user name in the JSON file.</summary>
        public string CredentialUserNamePath { get; set; } = "nextcloud.username";

        /// <summary>Dotted path of the password in the JSON file.</summary>
        public string CredentialPasswordPath { get; set; } = "nextcloud.password";

        /// <summary>User name for CredentialSource OutlookAccount; empty = user name of the Outlook account.</summary>
        public string UserName { get; set; }

        /// <summary>Outlook account whose password is used (display name or SMTP address); empty = default account.</summary>
        public string OutlookAccount { get; set; }

        public int IntervalMinutes { get; set; } = 15;
        public int RemoveAfterMissing { get; set; } = 2;
        public int SynchronizationIntervalMinutes { get; set; } = 15;
        public int? DaysToSynchronizeInThePast { get; set; }
        public int? DaysToSynchronizeInTheFuture { get; set; }

        public bool Calendars { get; set; } = true;
        public bool AddressBooks { get; set; } = true;
        public bool TaskLists { get; set; } = false;
        public bool IncludeShared { get; set; } = true;
        public bool RemindersForShared { get; set; } = true;

        /// <summary>Remove every profile auto discovery does not manage (hand-made profiles for offered collections are taken over).</summary>
        public bool ManagedProfilesOnly { get; set; }

        public IReadOnlyList<string> ExcludeCalendars { get; set; } = new string[0];
        public IReadOnlyList<string> ExcludeAddressBooks { get; set; } = new string[0];
        public IReadOnlyList<string> ExcludeTaskLists { get; set; } = new string[0];

        /// <summary>Appended to the Outlook folder name, e.g. " (Nextcloud)"; empty by default.</summary>
        public string FolderSuffix { get; set; } = string.Empty;

        public bool IsUsable => Enabled && !string.IsNullOrWhiteSpace(ServerUrl);

        public static AutoDiscoveryConfiguration Load()
        {
            var keys = new List<RegistryKey>();
            try
            {
                AddIfExists(keys, Registry.LocalMachine, PolicyKeyPath);
                AddIfExists(keys, Registry.CurrentUser, PolicyKeyPath);
                AddIfExists(keys, Registry.CurrentUser, UserKeyPath);
                return FromValues(name => keys.Select(k => k.GetValue(name)).FirstOrDefault(v => v != null));
            }
            finally
            {
                foreach (var key in keys)
                    key.Dispose();
            }
        }

        private static void AddIfExists(List<RegistryKey> keys, RegistryKey hive, string path)
        {
            var key = hive.OpenSubKey(path, false);
            if (key != null)
                keys.Add(key);
        }

        /// <summary>Builds the configuration from a value lookup (registry value name -> value or null); separated from the registry for tests.</summary>
        public static AutoDiscoveryConfiguration FromValues(Func<string, object> value)
        {
            var c = new AutoDiscoveryConfiguration();
            c.Enabled = Bool(value("Enabled"), c.Enabled);
            c.ServerUrl = Text(value("ServerUrl"));
            c.CredentialSource = string.Equals(Text(value("CredentialSource")), "file", StringComparison.OrdinalIgnoreCase) ? CredentialSource.File : CredentialSource.OutlookAccount;
            c.CredentialFile = Text(value("CredentialFile"));
            c.CredentialUserNamePath = Text(value("CredentialUserNamePath")) ?? c.CredentialUserNamePath;
            c.CredentialPasswordPath = Text(value("CredentialPasswordPath")) ?? c.CredentialPasswordPath;
            c.UserName = Text(value("UserName"));
            c.OutlookAccount = Text(value("OutlookAccount"));
            c.IntervalMinutes = Math.Max(5, Int(value("IntervalMinutes")) ?? c.IntervalMinutes);
            c.RemoveAfterMissing = Math.Max(1, Int(value("RemoveAfterMissing")) ?? c.RemoveAfterMissing);
            c.SynchronizationIntervalMinutes = Math.Max(1, Int(value("SynchronizationIntervalMinutes")) ?? c.SynchronizationIntervalMinutes);
            c.DaysToSynchronizeInThePast = Int(value("DaysToSynchronizeInThePast"));
            c.DaysToSynchronizeInTheFuture = Int(value("DaysToSynchronizeInTheFuture"));
            c.Calendars = Bool(value("Calendars"), c.Calendars);
            c.AddressBooks = Bool(value("AddressBooks"), c.AddressBooks);
            c.TaskLists = Bool(value("TaskLists"), c.TaskLists);
            c.IncludeShared = Bool(value("IncludeShared"), c.IncludeShared);
            c.RemindersForShared = Bool(value("RemindersForShared"), c.RemindersForShared);
            c.ManagedProfilesOnly = Bool(value("ManagedProfilesOnly"), c.ManagedProfilesOnly);
            c.ExcludeCalendars = List(value("ExcludeCalendars"));
            c.ExcludeAddressBooks = List(value("ExcludeAddressBooks"));
            c.ExcludeTaskLists = List(value("ExcludeTaskLists"));
            c.FolderSuffix = Text(value("FolderSuffix")) ?? c.FolderSuffix;
            return c;
        }

        public PlannerOptions ToPlannerOptions(string userName)
        {
            return new PlannerOptions
            {
                Calendars = new KindOptions { Enabled = Calendars, IncludeShared = IncludeShared, Exclude = ExcludeCalendars },
                AddressBooks = new KindOptions { Enabled = AddressBooks, IncludeShared = IncludeShared, Exclude = ExcludeAddressBooks },
                TaskLists = new KindOptions { Enabled = TaskLists, IncludeShared = IncludeShared, Exclude = ExcludeTaskLists },
                RemoveAfterMissing = RemoveAfterMissing,
                UserName = userName,
                ManagedProfilesOnly = ManagedProfilesOnly
            };
        }

        private static string Text(object value)
        {
            var text = value as string;
            if (text == null)
            {
                var lines = value as string[];
                text = lines != null ? string.Join(";", lines) : value?.ToString();
            }

            return string.IsNullOrWhiteSpace(text) ? null : Environment.ExpandEnvironmentVariables(text.Trim());
        }

        private static int? Int(object value)
        {
            if (value is int)
                return (int) value;
            int parsed;
            return value != null && int.TryParse(value.ToString(), out parsed) ? parsed : (int?) null;
        }

        private static bool Bool(object value, bool defaultValue)
        {
            var number = Int(value);
            if (number.HasValue)
                return number.Value != 0;
            var text = value as string;
            if (text != null)
            {
                if (string.Equals(text.Trim(), "true", StringComparison.OrdinalIgnoreCase))
                    return true;
                if (string.Equals(text.Trim(), "false", StringComparison.OrdinalIgnoreCase))
                    return false;
            }

            return defaultValue;
        }

        /// <summary>REG_MULTI_SZ, or REG_SZ separated by ';' or ','.</summary>
        private static IReadOnlyList<string> List(object value)
        {
            var lines = value as string[];
            IEnumerable<string> parts = lines ?? (value as string ?? string.Empty).Split(';', ',');
            return parts.Select(p => p.Trim()).Where(p => p.Length > 0).ToArray();
        }
    }
}
