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
using CalDavSynchronizer.AutoDiscovery;
using NUnit.Framework;

namespace CalDavSynchronizer.UnitTest.AutoDiscovery
{
    [TestFixture]
    public class AutoDiscoveryPlannerFixture
    {
        private const string Base = "https://cloud.example.org/remote.php/dav/";

        private static RemoteResource Calendar(string slug, string name = null, bool shared = false, bool readOnly = false) =>
            new RemoteResource { Kind = ResourceKind.Calendar, Url = Base + "calendars/anna/" + slug + "/", Name = name ?? slug, Shared = shared, ReadOnly = readOnly };

        private static RemoteResource AddressBook(string slug, string name = null) =>
            new RemoteResource { Kind = ResourceKind.AddressBook, Url = Base + "addressbooks/users/anna/" + slug + "/", Name = name ?? slug };

        private static ManagedProfile Managed(RemoteResource remote, string name = null) =>
            new ManagedProfile { ProfileId = Guid.NewGuid(), Kind = remote.Kind, Url = remote.Url, Name = name ?? remote.Name, ReadOnly = remote.ReadOnly, FolderCreated = true };

        private static PlannerInput Input(IEnumerable<RemoteResource> calendars, IEnumerable<RemoteResource> addressBooks = null, params ManagedProfile[] managed)
        {
            var remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>>();
            if (calendars != null)
                remote[ResourceKind.Calendar] = calendars.ToArray();
            if (addressBooks != null)
                remote[ResourceKind.AddressBook] = addressBooks.ToArray();
            return new PlannerInput { Remote = remote, Managed = managed };
        }

        private static List<PlannedAction> Actions(PlannerResult result, ActionType type) => result.Actions.Where(a => a.Type == type).ToList();

        [Test]
        public void CreatesProfilesForNewCollections()
        {
            var result = AutoDiscoveryPlanner.Plan(Input(new[] { Calendar("personal"), Calendar("team_shared_by_simon", shared: true) }, new[] { AddressBook("contacts") }));

            Assert.That(Actions(result, ActionType.Create).Select(a => a.Remote.Name), Is.EquivalentTo(new[] { "personal", "team_shared_by_simon", "contacts" }));
        }

        [Test]
        public void DoesNotCreateAgainWhatIsManaged()
        {
            var personal = Calendar("personal");
            var result = AutoDiscoveryPlanner.Plan(Input(new[] { personal }, null, Managed(personal)));

            Assert.That(result.Actions, Is.Empty);
        }

        [Test]
        public void RenamesWhenTheServerNameChanged()
        {
            var personal = Calendar("personal", "Persönlich");
            var result = AutoDiscoveryPlanner.Plan(Input(new[] { personal }, null, Managed(personal, "Personal")));

            var rename = Actions(result, ActionType.Rename).Single();
            Assert.That(rename.Remote.Name, Is.EqualTo("Persönlich"));
        }

        [Test]
        public void ReportsChangedAccess()
        {
            var team = Calendar("team", readOnly: true);
            var managed = Managed(team);
            managed.ReadOnly = false;

            var result = AutoDiscoveryPlanner.Plan(Input(new[] { team }, null, managed));

            Assert.That(Actions(result, ActionType.ChangeAccess).Single().Remote.ReadOnly, Is.True);
        }

        [Test]
        public void RemovesOnlyAfterTheConfiguredNumberOfMissingListings()
        {
            var personal = Calendar("personal");
            var gone = Calendar("old");
            var managed = Managed(gone);

            var first = AutoDiscoveryPlanner.Plan(Input(new[] { personal }, null, Managed(personal), managed));
            Assert.That(Actions(first, ActionType.Remove), Is.Empty);
            Assert.That(first.Warnings, Has.Some.Contains("removal deferred"));

            var secondInput = Input(new[] { personal }, null, Managed(personal), managed);
            secondInput.State = first.State;
            var second = AutoDiscoveryPlanner.Plan(secondInput);

            Assert.That(Actions(second, ActionType.Remove).Single().Managed.ProfileId, Is.EqualTo(managed.ProfileId));
            Assert.That(second.State.Missing, Is.Empty);
        }

        [Test]
        public void ReappearingCollectionResetsTheMissingCounter()
        {
            var personal = Calendar("personal");
            var flaky = Calendar("flaky");
            var managed = Managed(flaky);

            var first = AutoDiscoveryPlanner.Plan(Input(new[] { personal }, null, Managed(personal), managed));
            var backInput = Input(new[] { personal, flaky }, null, Managed(personal), managed);
            backInput.State = first.State;
            var back = AutoDiscoveryPlanner.Plan(backInput);
            var againInput = Input(new[] { personal }, null, Managed(personal), managed);
            againInput.State = back.State;
            var again = AutoDiscoveryPlanner.Plan(againInput);

            Assert.That(Actions(again, ActionType.Remove), Is.Empty);
        }

        [Test]
        public void FailedListingChangesNothing()
        {
            var personal = Calendar("personal");
            var input = Input(null, null, Managed(personal));
            input.State.Missing[AutoDiscoveryPlanner.Key(ResourceKind.Calendar, personal.Url)] = 1;

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(result.Actions, Is.Empty);
            Assert.That(result.State.Missing.Values.Single(), Is.EqualTo(1));
        }

        [Test]
        public void EmptyServerListRemovesNothing()
        {
            var personal = Calendar("personal");
            var input = Input(new RemoteResource[0], null, Managed(personal));
            input.Options.RemoveAfterMissing = 1;

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(result.Actions, Is.Empty);
            Assert.That(result.Warnings, Has.Some.Contains("no collections"));
        }

        [Test]
        public void ExcludedCollectionsAreNotCreatedAndRemovedAtOnce()
        {
            var birthdays = Calendar("contact_birthdays", "Kontakt-Geburtstage");
            var personal = Calendar("personal");
            var input = Input(new[] { personal, birthdays }, null, Managed(birthdays));
            input.Options.Calendars.Exclude = new[] { "contact_birthdays" };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Create).Single().Remote.Url, Is.EqualTo(personal.Url));
            Assert.That(Actions(result, ActionType.Remove).Single().Reason, Is.EqualTo("excluded by configuration"));
        }

        [Test]
        public void ExcludePatternsMatchSlugOrNameCaseInsensitive()
        {
            Assert.That(AutoDiscoveryPlanner.GlobMatch("z-*-generated--*", "z-server-generated--system"), Is.True);
            Assert.That(AutoDiscoveryPlanner.GlobMatch("CONTACT_BIRTHDAYS", "contact_birthdays"), Is.True);
            Assert.That(AutoDiscoveryPlanner.GlobMatch("team", "team-2"), Is.False);
            Assert.That(AutoDiscoveryPlanner.GlobMatch("a.b", "axb"), Is.False);
        }

        [Test]
        public void SharedCollectionsCanBeLeftOut()
        {
            var input = Input(new[] { Calendar("personal"), Calendar("team_shared_by_simon", shared: true) });
            input.Options.Calendars.IncludeShared = false;

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Create).Single().Remote.Name, Is.EqualTo("personal"));
        }

        [Test]
        public void TakesOverAProfileSetUpByHand()
        {
            var personal = Calendar("personal");
            var input = Input(new[] { personal });
            input.Options.UserName = "anna";
            input.Unmanaged = new[]
            {
                new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = personal.Url, UserName = "someone-else" },
                new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = personal.Url.TrimEnd('/'), UserName = "Anna" }
            };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Create), Is.Empty);
            Assert.That(Actions(result, ActionType.Adopt).Single().Unmanaged.UserName, Is.EqualTo("Anna"));
        }

        [Test]
        public void ProfileDeletedByUserIsNotCreatedAgainUntilTheCollectionDisappears()
        {
            var team = Calendar("team");
            var personal = Calendar("personal");
            var deleted = Managed(team);

            var first = AutoDiscoveryPlanner.Plan(new PlannerInput
            {
                Remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>> { { ResourceKind.Calendar, new[] { personal, team } } },
                Managed = new[] { Managed(personal) },
                DeletedByUser = new[] { deleted }
            });
            Assert.That(Actions(first, ActionType.Forget).Single().Managed.ProfileId, Is.EqualTo(deleted.ProfileId));
            Assert.That(Actions(first, ActionType.Create), Is.Empty);

            var gone = AutoDiscoveryPlanner.Plan(new PlannerInput
            {
                Remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>> { { ResourceKind.Calendar, new[] { personal } } },
                Managed = new[] { Managed(personal) },
                State = first.State
            });
            Assert.That(gone.State.Dismissed, Is.Empty);

            var sharedAgain = AutoDiscoveryPlanner.Plan(new PlannerInput
            {
                Remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>> { { ResourceKind.Calendar, new[] { personal, team } } },
                Managed = new[] { Managed(personal) },
                State = gone.State
            });
            Assert.That(Actions(sharedAgain, ActionType.Create).Single().Remote.Url, Is.EqualTo(team.Url));
        }

        [Test]
        public void DismissedCalendarIsKeptWhenOnlyTheAddressBookListingRan()
        {
            var team = Calendar("team");
            var state = new PlannerState();
            state.Dismissed.Add(AutoDiscoveryPlanner.Key(ResourceKind.Calendar, team.Url));

            var result = AutoDiscoveryPlanner.Plan(new PlannerInput
            {
                Remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>> { { ResourceKind.AddressBook, new[] { AddressBook("contacts") } } },
                State = state
            });

            Assert.That(result.State.Dismissed, Has.Count.EqualTo(1));
        }

        [Test]
        public void CalendarAndTaskListWithTheSameUrlAreIndependent()
        {
            var url = Base + "calendars/anna/personal/";
            var input = new PlannerInput
            {
                Remote = new Dictionary<ResourceKind, IReadOnlyList<RemoteResource>>
                {
                    { ResourceKind.Calendar, new[] { new RemoteResource { Kind = ResourceKind.Calendar, Url = url, Name = "Persönlich" } } },
                    { ResourceKind.TaskList, new[] { new RemoteResource { Kind = ResourceKind.TaskList, Url = url, Name = "Persönlich" } } }
                },
                Managed = new[] { new ManagedProfile { ProfileId = Guid.NewGuid(), Kind = ResourceKind.Calendar, Url = url, Name = "Persönlich" } },
                Options = new PlannerOptions { TaskLists = new KindOptions { Enabled = true } }
            };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Create).Single().Kind, Is.EqualTo(ResourceKind.TaskList));
        }

        [Test]
        public void DisabledKindIsNeitherCreatedNorRemoved()
        {
            var contacts = AddressBook("contacts");
            var input = Input(new RemoteResource[0], new RemoteResource[0], Managed(contacts));
            input.Options.AddressBooks.Enabled = false;
            input.Options.RemoveAfterMissing = 1;

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(result.Actions, Is.Empty);
        }

        [Test]
        public void DuplicateManagedProfilesAreRemoved()
        {
            var personal = Calendar("personal");
            var first = Managed(personal);
            var duplicate = Managed(personal);

            var result = AutoDiscoveryPlanner.Plan(Input(new[] { personal }, null, first, duplicate));

            Assert.That(Actions(result, ActionType.Remove).Single().Managed.ProfileId, Is.EqualTo(duplicate.ProfileId));
        }

        [Test]
        public void ManagedProfilesOnlyAdoptsMatchingAndRemovesOtherHandMadeProfiles()
        {
            var personal = Calendar("personal");
            var input = Input(new[] { personal }, new[] { AddressBook("contacts") });
            input.Options.UserName = "anna";
            input.Options.ManagedProfilesOnly = true;
            var mailLogin = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = personal.Url, UserName = "anna@example.org", Name = "Nextcloud" };
            var sameAgain = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = personal.Url, UserName = "anna", Name = "Nextcloud (2)" };
            var oldServer = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = "https://old.example.org/SOGo/dav/anna/Calendar/personal/", Name = "SOGo" };
            var noUrl = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = "", Name = "Google" };
            input.Unmanaged = new[] { mailLogin, sameAgain, oldServer, noUrl };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Adopt).Single().Unmanaged.ProfileId, Is.EqualTo(mailLogin.ProfileId));
            Assert.That(Actions(result, ActionType.RemoveUnmanaged).Select(a => a.Unmanaged.ProfileId), Is.EquivalentTo(new[] { sameAgain.ProfileId, oldServer.ProfileId, noUrl.ProfileId }));
        }

        [Test]
        public void AdoptsHandMadeProfilesThatUseTheOtherFormOfTheLoginName()
        {
            var personal = new RemoteResource { Kind = ResourceKind.Calendar, Url = Base + "calendars/anna@example.org/personal/", Name = "Personal" };
            var shared = new RemoteResource { Kind = ResourceKind.Calendar, Url = Base + "calendars/anna@example.org/personal_shared_by_bob/", Name = "Bob", Shared = true };
            var contacts = new RemoteResource { Kind = ResourceKind.AddressBook, Url = Base + "addressbooks/users/anna@example.org/team_shared_by_bob/", Name = "Team", Shared = true };
            var input = Input(new[] { personal, shared }, new[] { contacts });
            input.Options.ManagedProfilesOnly = true;
            var handShared = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = Base + "calendars/anna/personal_shared_by_bob/", Name = "Bob" };
            var handContacts = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = Base + "addressbooks/users/Anna/team_shared_by_bob/", Name = "Kontakte" };
            var otherUser = new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = Base + "calendars/bob/personal/", Name = "Bob direkt" };
            input.Unmanaged = new[] { handShared, handContacts, otherUser };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.Adopt).Select(a => a.Unmanaged.ProfileId), Is.EquivalentTo(new[] { handShared.ProfileId, handContacts.ProfileId }));
            Assert.That(Actions(result, ActionType.Create).Single().Remote.Url, Is.EqualTo(personal.Url));
            Assert.That(Actions(result, ActionType.RemoveUnmanaged).Single().Unmanaged.ProfileId, Is.EqualTo(otherUser.ProfileId));
        }

        [Test]
        public void ManagedProfilesOnlyKeepsHandMadeProfilesWhenAListingFailed()
        {
            var input = Input(new[] { Calendar("personal") }, null);
            input.Options.ManagedProfilesOnly = true;
            input.Unmanaged = new[] { new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = "https://old.example.org/cal/", Name = "Old" } };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.RemoveUnmanaged), Is.Empty);
            Assert.That(result.Warnings, Has.Some.Contains("not every listing succeeded"));
        }

        [Test]
        public void ManagedProfilesOnlyKeepsHandMadeProfilesWhenTheServerListsNothing()
        {
            var input = Input(new RemoteResource[0], new RemoteResource[0]);
            input.Options.ManagedProfilesOnly = true;
            input.Unmanaged = new[] { new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = "https://old.example.org/cal/", Name = "Old" } };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.RemoveUnmanaged), Is.Empty);
        }

        [Test]
        public void WithoutManagedProfilesOnlyHandMadeProfilesStay()
        {
            var input = Input(new[] { Calendar("personal") }, new RemoteResource[0]);
            input.Options.UserName = "anna";
            input.Unmanaged = new[] { new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = Calendar("personal").Url, UserName = "anna@example.org" }, new UnmanagedProfile { ProfileId = Guid.NewGuid(), Url = "https://old.example.org/cal/" } };

            var result = AutoDiscoveryPlanner.Plan(input);

            Assert.That(Actions(result, ActionType.RemoveUnmanaged), Is.Empty);
            Assert.That(Actions(result, ActionType.Adopt), Is.Empty);
            Assert.That(Actions(result, ActionType.Create), Has.Count.EqualTo(1));
        }

        [Test]
        public void NormalizesUrls()
        {
            Assert.That(AutoDiscoveryPlanner.NormalizeUrl("HTTPS://Cloud.Example.org/remote.php/dav/calendars/anna/pers%C3%B6nlich"), Is.EqualTo("https://cloud.example.org/remote.php/dav/calendars/anna/persönlich/"));
            Assert.That(AutoDiscoveryPlanner.NormalizeUrl("https://cloud.example.org:8443/x/"), Is.EqualTo("https://cloud.example.org:8443/x/"));
            Assert.That(AutoDiscoveryPlanner.SlugOf("https://cloud.example.org/remote.php/dav/addressbooks/users/anna/contacts/"), Is.EqualTo("contacts"));
        }

        [Test]
        public void ReadsConfigurationValues()
        {
            var values = new Dictionary<string, object>
            {
                { "Enabled", 1 },
                { "ServerUrl", "https://cloud.example.org/remote.php/dav/" },
                { "CredentialSource", "File" },
                { "CredentialFile", @"\\server\share$\%USERNAME%.json" },
                { "IntervalMinutes", 1 },
                { "ExcludeCalendars", new[] { "contact_birthdays", " " } },
                { "ExcludeAddressBooks", "z-*-generated--*; other" },
                { "RemindersForShared", "false" }
            };

            var configuration = AutoDiscoveryConfiguration.FromValues(name => values.ContainsKey(name) ? values[name] : null);

            Assert.That(configuration.IsUsable, Is.True);
            Assert.That(configuration.CredentialSource, Is.EqualTo(CredentialSource.File));
            Assert.That(configuration.CredentialFile, Does.Not.Contain("%USERNAME%"));
            Assert.That(configuration.IntervalMinutes, Is.EqualTo(5));
            Assert.That(configuration.ExcludeCalendars, Is.EqualTo(new[] { "contact_birthdays" }));
            Assert.That(configuration.ExcludeAddressBooks, Is.EqualTo(new[] { "z-*-generated--*", "other" }));
            Assert.That(configuration.RemindersForShared, Is.False);
            Assert.That(configuration.AddressBooks, Is.True);
            Assert.That(configuration.TaskLists, Is.False);
            Assert.That(configuration.ManagedProfilesOnly, Is.False);
            Assert.That(AutoDiscoveryConfiguration.FromValues(name => name == "ManagedProfilesOnly" ? (object) 1 : null).ToPlannerOptions("anna").ManagedProfilesOnly, Is.True);
        }

        [Test]
        public void IsNotUsableWithoutServerOrWhenDisabled()
        {
            Assert.That(AutoDiscoveryConfiguration.FromValues(name => null).IsUsable, Is.False);
            Assert.That(AutoDiscoveryConfiguration.FromValues(name => name == "ServerUrl" ? "https://x/" : null).IsUsable, Is.False);
        }
    }
}
