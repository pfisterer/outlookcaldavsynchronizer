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
using CalDavSynchronizer.DataAccess;

namespace CalDavSynchronizer.AutoDiscovery
{
    /// <summary>What auto discovery keeps between runs, stored as AutoDiscovery.xml next to the profile file of the Outlook profile (XmlSerializer, therefore lists instead of dictionaries).</summary>
    public class AutoDiscoveryState
    {
        public List<ManagedProfileEntry> Managed { get; set; } = new List<ManagedProfileEntry>();
        public List<MissingEntry> Missing { get; set; } = new List<MissingEntry>();
        public List<string> Dismissed { get; set; } = new List<string>();

        /// <summary>Fingerprint of a login the server rejected; no further attempts until the login changes, so the server's brute-force protection does not lock the office IP.</summary>
        public string RejectedLoginFingerprint { get; set; }

        public DateTime? LastSuccessfulRun { get; set; }

        public PlannerState ToPlannerState()
        {
            return new PlannerState
            {
                Missing = Missing.GroupBy(m => m.Key).ToDictionary(g => g.Key, g => g.First().Count),
                Dismissed = new HashSet<string>(Dismissed)
            };
        }

        public void SetPlannerState(PlannerState state)
        {
            Missing = state.Missing.Select(p => new MissingEntry { Key = p.Key, Count = p.Value }).ToList();
            Dismissed = state.Dismissed.OrderBy(d => d, StringComparer.Ordinal).ToList();
        }
    }

    public class ManagedProfileEntry
    {
        public Guid ProfileId { get; set; }
        public ResourceKind Kind { get; set; }
        public string Url { get; set; }
        public bool ReadOnly { get; set; }
        public bool FolderCreated { get; set; }

        /// <summary>Folder name auto discovery gave the Outlook folder; the folder is renamed only while it still has this name.</summary>
        public string FolderName { get; set; }
    }

    public class MissingEntry
    {
        public string Key { get; set; }
        public int Count { get; set; }
    }

    public class AutoDiscoveryStateDataAccess : FileDataAccess<AutoDiscoveryState>
    {
        public AutoDiscoveryStateDataAccess(string filePath)
            : base(filePath, () => new AutoDiscoveryState())
        {
        }
    }
}
