using Topo.Model.History;
using Topo.Model.Members;
using Topo.Model.Program;
using Topo.Model.Progress;
using Topo.Model.UnitReport;
using AdditionalAwardResults = Topo.Model.AdditionalAwards.GetUnitAchievementsResultModel;

namespace Topo.Model.SectionReport
{
    public class RosterPerson
    {
        public string Id { get; set; } = string.Empty;
        public string MemberNumber { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
    }

    // A unit's roster as it was when a report was issued. Terrain only knows who is in a unit now, so the next report
    // compares against this to name who has joined or left.
    public class RosterSnapshot
    {
        public DateTime SavedOn { get; set; }
        public List<RosterPerson> Youth { get; set; } = new List<RosterPerson>();
        public List<RosterPerson> Leaders { get; set; } = new List<RosterPerson>();
    }

    // What Terrain holds for one member that the report needs
    public class SectionMemberRecords
    {
        public UnitMemberBadges Badges { get; set; } = new UnitMemberBadges();
        // Badges are only read for members of the unit being reported on, not for the next section's members
        public bool BadgesLoaded { get; set; }
        public GetIntroductionResultsModel IntroToSection { get; set; } = new GetIntroductionResultsModel();
        public GetMemberAchievementsResultModel AllAchievements { get; set; } = new GetMemberAchievementsResultModel();
        // AllAchievements is only read for members invested in the period: it says where a new member came from, and whether
        // someone who has moved up has records from this section
        public bool AllAchievementsLoaded { get; set; }
    }

    public class NextSectionMember
    {
        public RosterPerson Person { get; set; } = new RosterPerson();
        public SectionMemberRecords Records { get; set; } = new SectionMemberRecords();
    }

    // Someone as Terrain lists them in one of the leader's groups: in a unit's member list, or in the group's
    public class TerrainListing
    {
        public string Id { get; set; } = string.Empty;
        public string MemberNumber { get; set; } = string.Empty;
        public string GroupId { get; set; } = string.Empty;
        public string GroupName { get; set; } = string.Empty;
        // Blank when the group lists them without a unit
        public string UnitId { get; set; } = string.Empty;
        public string UnitName { get; set; } = string.Empty;
        public bool AdultLeader { get; set; }
        public bool Active { get; set; } = true;
    }

    public class SectionReportInput
    {
        public string UnitId { get; set; } = string.Empty;
        public string UnitName { get; set; } = string.Empty;
        public string Section { get; set; } = string.Empty;
        public DateTime From { get; set; }
        public DateTime To { get; set; }
        public DateTime AsOf { get; set; } = DateTime.Now;
        public List<MemberListModel> CurrentMembers { get; set; } = new List<MemberListModel>();
        // By member id, for the unit's current youth
        public Dictionary<string, SectionMemberRecords> Records { get; set; } = new Dictionary<string, SectionMemberRecords>();
        public AdditionalAwardResults AdditionalAwards { get; set; } = new AdditionalAwardResults();
        public Dictionary<string, string> AwardNames { get; set; } = new Dictionary<string, string>();
        public List<UnitEventInput> Events { get; set; } = new List<UnitEventInput>();
        // The ids of every unit in the group, to tell a member from this group's younger section from one who joined from
        // another group. When empty, anyone with earlier records is taken to be from this group.
        public HashSet<string> GroupUnitIds { get; set; } = new HashSet<string>();
        public RosterSnapshot? Previous { get; set; }
        // Adults the leader has said are not leaders of this section (a group leader, say): the report leaves them out of the leaders, the events'
        // attendance and the new and departed leaders. Each is the member number, or the id when there is none (see SectionReportBuilder.KeyOf).
        public HashSet<string> NotLeaders { get; set; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // The members of the next section's unit, when the person can see it
        public List<NextSectionMember> NextSectionMembers { get; set; } = new List<NextSectionMember>();
        public string GroupId { get; set; } = string.Empty;
        // Everyone listed in the leader's groups, to tell what an adult from outside the unit is now
        public List<TerrainListing> Listings { get; set; } = new List<TerrainListing>();
        // The statuses the leader has chosen, by SectionReportBuilder.KeyOf. Anyone here is taken to be a leader.
        public Dictionary<string, OutsideLeaderStatus> LeaderStatuses { get; set; } = new Dictionary<string, OutsideLeaderStatus>(StringComparer.OrdinalIgnoreCase);
    }

    public static class SectionReportBuilder
    {
        private static readonly string[] SectionOrder = { "joey", "cub", "scout", "venturer", "rover" };

        // What a new member is given when they join. These are the group's own practice, not something Terrain records, so
        // they are listed here to be edited if the group changes what it hands out. A member who linked up from a younger
        // section of the group is given none of these.
        private static readonly string[] OffTheStreetItems =
            { "Group Tape", "Scarf", "Scarf Badge", "Region Badge", "Australian Scouting Badge", "World Scouting Badge" };
        private static readonly string[] AnotherGroupItems =
            { "Group Tape", "Scarf", "Scarf Badge", "Region Badge" };

        // The Introduction to Section that counts for a section: the latest one that has been awarded
        public static Topo.Model.Progress.Result? LatestIntro(GetIntroductionResultsModel intros, string section)
        {
            var key = Key(section);
            return intros.results
                .Where(r => r.status == "awarded" && Key(r.section) == key)
                .OrderByDescending(r => r.status_updated)
                .FirstOrDefault();
        }

        // Whether a member was invested into the section during the period, which is when the report needs to work out where they came from
        public static bool InvestedInPeriod(GetIntroductionResultsModel intros, string section, DateTime from, DateTime to)
        {
            var intro = LatestIntro(intros, section);
            if (intro == null)
            {
                return false;
            }
            var invested = ScoutingHistoryBuilder.AwardedDate(intro.date_awarded, intro.imported?.date_awarded, intro.status_updated);
            return invested.Date >= from.Date && invested.Date <= to.Date;
        }

        public static string NextSectionOf(string section)
        {
            var index = Array.IndexOf(SectionOrder, Key(section));
            return index < 0 || index + 1 >= SectionOrder.Length ? "" : SectionOrder[index + 1];
        }

        public static string PreviousSectionOf(string section)
        {
            var index = Array.IndexOf(SectionOrder, Key(section));
            return index <= 0 ? "" : SectionOrder[index - 1];
        }

        // How a person is told apart from others in the report: their member number, or their id when they have none
        public static string KeyOf(MemberListModel member) => PersonKey(member.member_number, member.id);

        // The members without the adults who are not leaders of the section
        public static List<MemberListModel> WithoutNotLeaders(IEnumerable<MemberListModel> members, ISet<string> notLeaders) =>
            members.Where(m => !(UnitReportBuilder.IsLeader(m) && notLeaders.Contains(KeyOf(m)))).ToList();

        // One listing for each unit the group lists a member in, or one without a unit. An adult leader is 18 or over with a
        // leader's role in the group or the adult leader duty in a unit; unit leaders and patrol leaders are youth.
        public static IEnumerable<TerrainListing> ListingsOf(GroupMember member, string groupId, string groupName, DateTime today)
        {
            var theirUnits = member.units ?? Array.Empty<GroupMemberUnit>();
            var adult = DateTime.TryParseExact(member.date_of_birth, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out var born)
                && born <= today.AddYears(-18)
                && (member.role == "leader" || theirUnits.Any(u => u.duty == "adult_leader"));
            TerrainListing Listing(string unitId, string unitName) => new TerrainListing
            {
                Id = member.id,
                MemberNumber = member.member_number,
                GroupId = groupId,
                GroupName = groupName,
                UnitId = unitId,
                UnitName = unitName,
                AdultLeader = adult,
                Active = string.IsNullOrEmpty(member.status) || member.status == "active"
            };
            // a unit of another group is that group's business
            var units = theirUnits.Where(u => u.group == null || u.group.id == groupId).ToList();
            return units.Count == 0 ? new[] { Listing("", "") } : units.Select(u => Listing(u.id, u.name ?? ""));
        }

        public static RosterSnapshot TakeSnapshot(IEnumerable<MemberListModel> members, DateTime savedOn)
        {
            var list = Distinct(members);
            return new RosterSnapshot
            {
                SavedOn = savedOn,
                Youth = list.Where(m => !UnitReportBuilder.IsLeader(m)).Select(Person).ToList(),
                Leaders = UnitReportBuilder.LeadersOf(list).Select(Person).ToList()
            };
        }

        private static List<MemberListModel> Distinct(IEnumerable<MemberListModel> members) =>
            members.GroupBy(m => PersonKey(m.member_number, m.id), StringComparer.OrdinalIgnoreCase).Select(g => g.First()).ToList();

        public static SectionReportModel Build(SectionReportInput input)
        {
            var section = Key(input.Section);
            var model = new SectionReportModel
            {
                UnitId = input.UnitId,
                UnitName = input.UnitName,
                Section = section,
                NextSection = NextSectionOf(section),
                SavedRosterDate = input.Previous?.SavedOn
            };

            // a person listed twice is one person
            var members = WithoutNotLeaders(Distinct(input.CurrentMembers), input.NotLeaders);
            var youth = members.Where(m => !UnitReportBuilder.IsLeader(m)).ToList();
            var leaders = UnitReportBuilder.LeadersOf(members);
            var currentKeys = members.Select(m => PersonKey(m.member_number, m.id)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            model.CurrentYouth = youth.Count;
            model.CurrentLeaders = leaders.Count;
            model.Leaders = leaders
                .Select(l => new LeaderEntry { Name = Name(l), MemberNumber = l.member_number })
                .OrderBy(l => l.Name, StringComparer.OrdinalIgnoreCase).ToList();
            model.YouthHelpers = members.Where(UnitReportBuilder.IsYouthHelper)
                .Select(l => new LeaderEntry { Name = Name(l), MemberNumber = l.member_number })
                .OrderBy(l => l.Name, StringComparer.OrdinalIgnoreCase).ToList();
            model.Ages = AgeProfileOf(youth, section);

            var outside = OutsideLeadersOf(input, leaders, currentKeys);
            AddInvestedAndNew(input, model, youth, section);
            AddDepartures(input, model, currentKeys, outside, section);
            AddNewLeaders(input, model, leaders);
            model.OutsideLeaders = outside.Values.OrderBy(l => l.Name, StringComparer.OrdinalIgnoreCase).ToList();
            AddEvents(input, model, outside);
            AddBadges(input, model, youth, section);
            return model;
        }

        // Builds a unit's report again after the leader changes a status, keeping why each youth left
        public static SectionReportModel Rebuild(SectionReportInput input, SectionReportModel previous)
        {
            var model = Build(input);
            var chosen = previous.Departed.ToDictionary(d => d.Key, d => d.Status, StringComparer.OrdinalIgnoreCase);
            foreach (var departed in model.Departed)
            {
                if (chosen.TryGetValue(departed.Key, out var status))
                {
                    departed.Status = status;
                }
            }
            return model;
        }

        // The adults who are not the unit's leaders now: those the saved roster had as leaders, and those who came to the unit's
        // own events in the period. Terrain's attendance doesn't say who is an adult, so that comes from the groups' member
        // lists. Someone in no list counts as a leader only if an event records them as one or the leader says so.
        private static Dictionary<string, OutsideLeader> OutsideLeadersOf(SectionReportInput input, List<MemberListModel> leaders, HashSet<string> currentKeys)
        {
            var outside = new Dictionary<string, OutsideLeader>(StringComparer.OrdinalIgnoreCase);
            var leaderKeys = leaders.Select(l => PersonKey(l.member_number, l.id)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var listings = input.Listings.ToLookup(l => PersonKey(l.MemberNumber, l.Id), StringComparer.OrdinalIgnoreCase);
            var formerLeaders = (input.Previous?.Leaders ?? new List<RosterPerson>())
                .Select(p => PersonKey(p.MemberNumber, p.Id)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var knownYouth = (input.Previous?.Youth ?? new List<RosterPerson>()).Concat(input.NextSectionMembers.Select(n => n.Person))
                .Select(p => PersonKey(p.MemberNumber, p.Id)).ToHashSet(StringComparer.OrdinalIgnoreCase);

            void Add(string key, string name, string found)
            {
                if (outside.ContainsKey(key) || leaderKeys.Contains(key) || input.NotLeaders.Contains(key))
                {
                    return;
                }
                var theirs = listings[key].ToList();
                var chosen = input.LeaderStatuses.TryGetValue(key, out var status);
                outside[key] = new OutsideLeader
                {
                    Key = key,
                    Name = name,
                    Source = WhereNow(input, theirs) ?? found,
                    Status = chosen ? status : StatusOf(input, theirs, formerLeaders.Contains(key), currentKeys.Contains(key)),
                    Chosen = chosen
                };
            }

            foreach (var person in input.Previous?.Leaders ?? new List<RosterPerson>())
            {
                var when = input.Previous!.SavedOn.ToString("d MMM yyyy", System.Globalization.CultureInfo.InvariantCulture);
                Add(PersonKey(person.MemberNumber, person.Id), person.Name, $"On the roster saved {when}");
            }

            foreach (var evt in EventsInPeriod(input).Where(e => e.Scope != "group"))
            {
                var recordedAsLeader = (evt.Event.attendance?.leader_members ?? new Attendance_Members[0])
                    .Select(a => PersonKey(a.member_number, a.id)).ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (var person in Attendees(evt.Event, input.NotLeaders))
                {
                    var key = PersonKey(person.member_number, person.id);
                    if (currentKeys.Contains(key))
                    {
                        continue;
                    }
                    var theirs = listings[key].ToList();
                    var isLeader = input.LeaderStatuses.ContainsKey(key)
                        || theirs.Any(l => l.AdultLeader)
                        || (theirs.Count == 0 && !knownYouth.Contains(key) && recordedAsLeader.Contains(key));
                    if (isLeader)
                    {
                        Add(key, $"{person.first_name} {person.last_name}".Trim(), "Came to an event in the period");
                    }
                }
            }
            return outside;
        }

        // Terrain only shows the groups the leader belongs to, so someone in none of them may have left Scouting or moved to
        // another group: that is Unknown. A move is only told apart from a visit for someone an earlier roster had as a leader.
        // Where more than one applies, the first wins: left Scouting, moved group, moved section, moved role.
        private static OutsideLeaderStatus StatusOf(SectionReportInput input, List<TerrainListing> theirs, bool ledHere, bool inUnit)
        {
            var active = theirs.Where(l => l.Active).ToList();
            if (theirs.Count > 0 && active.Count == 0)
            {
                return OutsideLeaderStatus.LeftScouting;
            }
            if (!ledHere)
            {
                return active.Count > 0 ? OutsideLeaderStatus.GuestLeader : OutsideLeaderStatus.Unknown;
            }
            if (!inUnit && active.Count == 0)
            {
                return OutsideLeaderStatus.Unknown;
            }
            if (!inUnit && active.All(l => l.GroupId != input.GroupId))
            {
                return OutsideLeaderStatus.MovedGroup;
            }
            if (active.Any(l => l.GroupId == input.GroupId && l.UnitId != "" && l.UnitId != input.UnitId))
            {
                return OutsideLeaderStatus.MovedSection;
            }
            return OutsideLeaderStatus.MovedRole;
        }

        // Where Terrain lists someone other than this unit, if it does
        private static string? WhereNow(SectionReportInput input, List<TerrainListing> theirs)
        {
            var elsewhere = theirs.Where(l => l.Active && l.UnitId != input.UnitId).ToList();
            var units = elsewhere.Where(l => l.GroupId == input.GroupId && l.UnitName != "").Select(l => l.UnitName).Distinct().ToList();
            if (units.Count > 0)
            {
                return "In " + string.Join(", ", units);
            }
            var otherGroup = elsewhere.FirstOrDefault(l => l.GroupId != input.GroupId && l.GroupName != "");
            if (otherGroup != null)
            {
                return "In " + otherGroup.GroupName;
            }
            if (elsewhere.Count > 0)
            {
                return "In the group";
            }
            return theirs.Any(l => l.Active) ? "Still in the unit" : null;
        }

        // Invested = has an Introduction to Section for this section. New = invested in the period, and a new member came
        // from a younger section if Terrain holds anything for them from one, otherwise they came off the street.
        private static void AddInvestedAndNew(SectionReportInput input, SectionReportModel model, List<MemberListModel> youth, string section)
        {
            var rank = Array.IndexOf(SectionOrder, section);
            foreach (var member in youth)
            {
                if (!input.Records.TryGetValue(member.id, out var records))
                {
                    continue;
                }

                var intro = LatestIntro(records.IntroToSection, section);
                if (intro == null)
                {
                    continue;
                }

                model.InvestedYouth++;
                var invested = ScoutingHistoryBuilder.AwardedDate(intro.date_awarded, intro.imported?.date_awarded, intro.status_updated);
                if (invested.Date < input.From.Date || invested.Date > input.To.Date)
                {
                    continue;
                }

                model.InvestedInPeriod++;
                model.NewMembers.Add(new NewMember { Name = Name(member), Origin = OriginOf(input, records, rank) });
            }
            model.NewMembers = model.NewMembers.OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        // Where a new member came from, from what Terrain holds for them: records submitted under another unit of this
        // group mean they linked up (or moved up) here, records only under units outside it mean they joined from another
        // group, and nothing at all means they are new to Scouting.
        private static NewMemberOrigin OriginOf(SectionReportInput input, SectionMemberRecords records, int rank)
        {
            var elsewhere = records.AllAchievements.results
                .Select(r => r.latest_submission?.unit_id ?? "")
                .Where(unit => unit != "" && unit != input.UnitId)
                .Distinct()
                .ToList();
            var earlierSection = records.AllAchievements.results.Any(r =>
            {
                var recordRank = Array.IndexOf(SectionOrder, Key(r.section));
                return recordRank >= 0 && recordRank < rank;
            });

            if (elsewhere.Any(unit => input.GroupUnitIds.Contains(unit)))
            {
                return NewMemberOrigin.YoungerSection;
            }
            if (input.GroupUnitIds.Count > 0 && elsewhere.Count > 0)
            {
                return NewMemberOrigin.AnotherGroup;
            }
            // records with no unit on them (imported ones) or no way to tell the group's units apart: assume this group
            return earlierSection ? NewMemberOrigin.YoungerSection : NewMemberOrigin.OffTheStreet;
        }

        // The items given to new members: everyone new to Scouting gets the full set, and someone from another group the
        // first four. Counted per item.
        private static List<UnitBadgeCount> InvestitureItems(SectionReportModel model)
        {
            var counts = new Dictionary<string, int>();
            foreach (var item in OffTheStreetItems)
                counts[item] = model.NewOffTheStreet;
            foreach (var item in AnotherGroupItems)
                counts[item] = counts.GetValueOrDefault(item) + model.NewFromAnotherGroup;
            return counts.Where(c => c.Value > 0).Select(c => new UnitBadgeCount { Name = c.Key, Count = c.Value }).ToList();
        }

        // Which youth are no longer in the unit: people now in the next section's unit, anyone on the roster saved by the last
        // report who has gone, and anyone who came to the unit's events in the period, is not a member now and isn't known to
        // be a leader.
        private static void AddDepartures(SectionReportInput input, SectionReportModel model, HashSet<string> currentKeys,
            Dictionary<string, OutsideLeader> outside, string section)
        {
            var departed = new Dictionary<string, DepartedMember>(StringComparer.OrdinalIgnoreCase);
            var nextSection = model.NextSection;
            var nextKeys = input.NextSectionMembers.Select(n => PersonKey(n.Person.MemberNumber, n.Person.Id)).ToHashSet(StringComparer.OrdinalIgnoreCase);

            var listed = input.Listings.Select(l => PersonKey(l.MemberNumber, l.Id)).ToHashSet(StringComparer.OrdinalIgnoreCase);

            void Add(string id, string number, string name, string source, bool fromEvent = false)
            {
                var key = PersonKey(number, id);
                // someone the leader has said is a leader is not a youth who left
                if (input.LeaderStatuses.ContainsKey(key))
                {
                    return;
                }
                if (!departed.TryGetValue(key, out var entry))
                {
                    entry = new DepartedMember { Id = id, MemberNumber = number, Name = name, Source = source };
                    entry.CouldBeLeader = fromEvent && !listed.Contains(key) && !nextKeys.Contains(key);
                    // someone now in the next section's unit has moved up
                    if (nextKeys.Contains(key))
                    {
                        entry.Status = DepartureStatus.MovedUp;
                        entry.Source = $"Now in {ScoutingHistoryBuilder.Title(nextSection)}s";
                    }
                    departed[key] = entry;
                }
            }

            // Moving up in the period: invested in the next section in the period, with records from this section
            foreach (var next in input.NextSectionMembers)
            {
                var key = PersonKey(next.Person.MemberNumber, next.Person.Id);
                if (currentKeys.Contains(key))
                {
                    continue;
                }
                var intro = LatestIntro(next.Records.IntroToSection, nextSection);
                if (intro == null)
                {
                    continue;
                }
                var invested = ScoutingHistoryBuilder.AwardedDate(intro.date_awarded, intro.imported?.date_awarded, intro.status_updated);
                if (invested.Date < input.From.Date || invested.Date > input.To.Date)
                {
                    continue;
                }
                if (next.Records.AllAchievements.results.Any(r => Key(r.section) == section))
                {
                    Add(next.Person.Id, next.Person.MemberNumber, next.Person.Name, "");
                }
            }

            if (input.Previous != null)
            {
                var when = input.Previous.SavedOn.ToString("d MMM yyyy", System.Globalization.CultureInfo.InvariantCulture);
                foreach (var person in input.Previous.Youth.Where(p => !currentKeys.Contains(PersonKey(p.MemberNumber, p.Id))))
                    Add(person.Id, person.MemberNumber, person.Name, $"On the roster saved {when}");
            }

            foreach (var evt in EventsInPeriod(input).Where(e => e.Scope != "group"))
            {
                foreach (var person in Attendees(evt.Event, input.NotLeaders))
                {
                    var key = PersonKey(person.member_number, person.id);
                    if (currentKeys.Contains(key) || outside.ContainsKey(key))
                    {
                        continue;
                    }
                    Add(person.id, person.member_number, $"{person.first_name} {person.last_name}".Trim(), "Came to an event in the period", fromEvent: true);
                }
            }

            model.Departed = departed.Values.OrderBy(d => d.Name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        // New leaders can only be named against a roster saved by an earlier report
        private static void AddNewLeaders(SectionReportInput input, SectionReportModel model, List<MemberListModel> leaders)
        {
            if (input.Previous == null)
            {
                return;
            }
            var previousKeys = input.Previous.Leaders.Select(p => PersonKey(p.MemberNumber, p.Id)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            model.NewLeaders = leaders
                .Where(l => !previousKeys.Contains(PersonKey(l.member_number, l.id)))
                .Select(Name).OrderBy(n => n, StringComparer.OrdinalIgnoreCase).ToList();
        }

        // Past events (from the start of the period up to now or the end of the period) and the ones still to come
        private static void AddEvents(SectionReportInput input, SectionReportModel model, Dictionary<string, OutsideLeader> outside)
        {
            var current = WithoutNotLeaders(Distinct(input.CurrentMembers), input.NotLeaders).ToDictionary(m => PersonKey(m.member_number, m.id), m => m, StringComparer.OrdinalIgnoreCase);
            ReportEvent ToReportEvent(UnitEventInput item)
            {
                var evt = item.Event;
                var youth = 0;
                var leaders = 0;
                foreach (var person in Attendees(evt, input.NotLeaders))
                {
                    var key = PersonKey(person.member_number, person.id);
                    // a group event also lists other units' members, so only this unit's own are counted
                    if (item.Scope == "group" && !current.ContainsKey(key))
                    {
                        continue;
                    }
                    var isLeader = current.TryGetValue(key, out var member) ? UnitReportBuilder.IsLeader(member) : outside.ContainsKey(key);
                    if (isLeader)
                    {
                        leaders++;
                    }
                    else
                    {
                        youth++;
                    }
                }
                return new ReportEvent
                {
                    Title = evt.title,
                    Start = evt.start_datetime,
                    ChallengeArea = ScoutingHistoryBuilder.Title(evt.challenge_area),
                    YouthAttended = youth,
                    LeadersAttended = leaders
                };
            }

            model.PastEvents = EventsInPeriod(input).Select(ToReportEvent).OrderBy(e => e.Start).ToList();
            model.UpcomingEvents = DistinctEvents(input)
                .Where(e => e.Event.start_datetime > input.AsOf && e.Event.start_datetime.Date >= input.From.Date && e.Event.start_datetime.Date <= input.To.Date)
                .Select(ToReportEvent).OrderBy(e => e.Start).ToList();
        }

        // Badges awarded in the period (an approved one has not been handed over yet) to the unit's current youth while in
        // this section
        private static void AddBadges(SectionReportInput input, SectionReportModel model, List<MemberListModel> youth, string section)
        {
            bool InSection(string recordSection) => Key(recordSection) == section;
            bool InPeriod(string? dateAwarded, string? imported, DateTime updated)
            {
                var date = ScoutingHistoryBuilder.AwardedDate(dateAwarded, imported, updated);
                return date >= input.From.Date && date <= input.To.Date;
            }

            var youthIds = youth.Select(m => m.id).ToHashSet();
            var milestones = new SortedDictionary<int, int>();
            var oas = new SortedDictionary<(string stream, int stage), int>();
            var oasProgressions = 0;
            var sia = new SortedDictionary<string, int>();
            foreach (var records in input.Records.Where(r => youthIds.Contains(r.Key)).Select(r => r.Value))
            {
                var badges = records.Badges;
                foreach (var r in badges.Milestones.results.Where(r => r.status == "awarded" && InSection(r.section) && InPeriod(r.date_awarded, r.imported?.date_awarded, r.status_updated)))
                    milestones[r.achievement_meta.stage] = milestones.GetValueOrDefault(r.achievement_meta.stage) + 1;

                var oasAwarded = badges.Oas.results.Where(r => r.status == "awarded" && InSection(r.section) && InPeriod(r.date_awarded, r.imported?.date_awarded, r.status_updated)).ToList();
                oasProgressions += oasAwarded.Sum(r => r.achievement_meta.stage >= 7 ? 2 : 1);

                // Only the highest level awarded to a member in a stream on one day needs a badge (they can jump several at once)
                var oasBadges = oasAwarded
                    .GroupBy(r => (stream: r.achievement_meta.stream, day: ScoutingHistoryBuilder.AwardedDate(r.date_awarded, r.imported?.date_awarded, r.status_updated).Date))
                    .Select(g => (stream: ScoutingHistoryBuilder.Title(g.Key.stream), stage: g.Max(r => r.achievement_meta.stage)));
                foreach (var badge in oasBadges)
                    oas[badge] = oas.GetValueOrDefault(badge) + 1;

                foreach (var r in badges.Sia.results.Where(r => r.status == "awarded" && InSection(r.section) && InPeriod(r.date_awarded, r.imported?.date_awarded, r.status_updated)))
                {
                    var area = ScoutingHistoryBuilder.SiaName(r.answers.special_interest_area_selection ?? "");
                    area = area == "" ? "Other" : area;
                    sia[area] = sia.GetValueOrDefault(area) + 1;
                }

                model.Badges.PeakAwards += badges.Peak.results.Count(r => r.status == "awarded" && InSection(r.section) && InPeriod(r.date_awarded, null, r.status_updated));
            }

            var awards = new SortedDictionary<string, int>();
            foreach (var r in input.AdditionalAwards.results.Where(r => r.status == "awarded" && youthIds.Contains(r.member_id) && InSection(r.section) && InPeriod(r.date_awarded, r.imported?.date_awarded, r.status_updated)))
            {
                var name = input.AwardNames.TryGetValue(r.achievement_meta.additional_award_id, out var title)
                    ? title
                    : ScoutingHistoryBuilder.Title(r.achievement_meta.additional_award_id);
                awards[name] = awards.GetValueOrDefault(name) + 1;
            }

            model.Badges.OasProgressions = oasProgressions;
            model.Badges.InvestitureItems = InvestitureItems(model);
            model.Badges.Milestones = milestones.Select(m => new UnitBadgeCount { Name = $"Milestone {m.Key}", Count = m.Value }).ToList();
            model.Badges.OasStages = oas.Select(o => new OasStageCount { Stream = o.Key.stream, Stage = o.Key.stage, Count = o.Value }).ToList();
            model.Badges.SiaCategories = sia.Select(s => new UnitBadgeCount { Name = s.Key, Count = s.Value }).ToList();
            model.Badges.AdditionalAwards = awards.Select(a => new UnitBadgeCount { Name = a.Key, Count = a.Value }).ToList();
        }

        // Events once each (the same event can come back from two calendars), not cancelled
        private static IEnumerable<UnitEventInput> DistinctEvents(SectionReportInput input) =>
            input.Events
                .GroupBy(e => e.Event.id)
                .Select(g => g.First())
                .Where(e => !e.Event.status.Contains("cancel", StringComparison.OrdinalIgnoreCase));

        private static IEnumerable<UnitEventInput> EventsInPeriod(SectionReportInput input) =>
            DistinctEvents(input).Where(e =>
                e.Event.start_datetime.Date >= input.From.Date
                && e.Event.start_datetime.Date <= input.To.Date
                && e.Event.start_datetime <= input.AsOf);

        // Everyone recorded as attending, once
        private static IEnumerable<Attendance_Members> Attendees(GetEventResultModel evt, ISet<string> notLeaders)
        {
            var attendance = evt.attendance;
            return (attendance?.attendee_members ?? new Attendance_Members[0])
                .Concat(attendance?.participant_members ?? new Attendance_Members[0])
                .Concat(attendance?.assistant_members ?? new Attendance_Members[0])
                .Concat(attendance?.leader_members ?? new Attendance_Members[0])
                .GroupBy(a => PersonKey(a.member_number, a.id), StringComparer.OrdinalIgnoreCase)
                .Select(g => g.First())
                .Where(a => !notLeaders.Contains(PersonKey(a.member_number, a.id)));
        }

        private static RosterPerson Person(MemberListModel member) =>
            new RosterPerson { Id = member.id, MemberNumber = member.member_number, Name = Name(member) };

        private static string Name(MemberListModel member) => $"{member.first_name} {member.last_name}".Trim();
        private static string Key(string? section) => (section ?? "").Trim().ToLowerInvariant();

        // The ages the sections cover, in whole years
        private static readonly Dictionary<string, (int from, int to)> SectionAges = new Dictionary<string, (int, int)>
        {
            ["joey"] = (5, 7), ["cub"] = (8, 10), ["scout"] = (11, 14), ["venturer"] = (15, 17), ["rover"] = (18, 25)
        };

        // "13y 4m" as years
        private static double? AgeInYears(MemberListModel member)
        {
            var match = System.Text.RegularExpressions.Regex.Match(member.age ?? "", @"^(\d+)y(?:\s*(\d+)m)?");
            if (!match.Success)
            {
                return null;
            }
            return int.Parse(match.Groups[1].Value) + (match.Groups[2].Success ? int.Parse(match.Groups[2].Value) / 12.0 : 0);
        }

        public static AgeProfile AgeProfileOf(IEnumerable<MemberListModel> youth, string section)
        {
            var ages = youth.Select(AgeInYears).Where(a => a != null).Select(a => a!.Value).OrderBy(a => a).ToList();
            var profile = new AgeProfile { Counted = ages.Count };
            if (ages.Count == 0)
            {
                return profile;
            }

            var (from, to) = SectionAges.TryGetValue(section, out var range) ? range : ((int)ages.First(), (int)ages.Last());
            from = Math.Min(from, (int)ages.First());
            to = Math.Max(to, (int)ages.Last());
            profile.AverageYears = ages.Average();
            profile.YoungestYears = ages.First();
            profile.OldestYears = ages.Last();
            profile.Buckets = Enumerable.Range(from, to - from + 1)
                .Select(age => new AgeBucket { Age = age, Count = ages.Count(a => (int)a == age) }).ToList();

            if (ages.Count >= 3 && profile.Buckets.Count > 1)
            {
                // how close the spread is to the same number at every age (entropy against the most it could be)
                var entropy = -profile.Buckets.Where(k => k.Count > 0).Sum(k => (double)k.Count / ages.Count * Math.Log((double)k.Count / ages.Count));
                profile.Evenness = entropy / Math.Log(profile.Buckets.Count);
                var middle = (from + to + 1) / 2.0;
                profile.Lean = (profile.AverageYears - middle) / ((to - from + 1) / 2.0);
            }
            return profile;
        }

        private static string PersonKey(string memberNumber, string id) => string.IsNullOrEmpty(memberNumber) ? id : memberNumber;
    }
}
