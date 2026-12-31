using Topo.Model.Members;

namespace Topo.Model.Program
{
    public static class UnitAttendance
    {
        // Who was recorded at an event, as a unit's attendance report should list them. A group event also lists other units' members, so
        // for those only the unit's own are kept; on any other event someone outside the unit stays, as they came to the unit's event.
        public static Attendance? Of(GetEventResultModel? evt, IEnumerable<MemberListModel> unitMembers)
        {
            if (evt?.attendance == null || !IsGroupEvent(evt))
            {
                return evt?.attendance;
            }
            var numbers = unitMembers.Select(m => m.member_number).ToHashSet();
            Attendance_Members[] Own(Attendance_Members[]? people) => (people ?? new Attendance_Members[0]).Where(p => numbers.Contains(p.member_number)).ToArray();
            // a new one, as the event may be kept and used by other pages
            return new Attendance
            {
                leader_members = Own(evt.attendance.leader_members),
                assistant_members = Own(evt.attendance.assistant_members),
                participant_members = Own(evt.attendance.participant_members),
                attendee_members = Own(evt.attendance.attendee_members)
            };
        }

        private static bool IsGroupEvent(GetEventResultModel evt) => (evt.invitees ?? new Invitee[0]).Any(i => i.invitee_type == "group");
    }
}
