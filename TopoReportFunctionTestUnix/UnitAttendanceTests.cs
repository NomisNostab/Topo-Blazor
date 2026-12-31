using Topo.Model.Members;
using Topo.Model.Program;

namespace TopoReportFunctionTest
{
    [TestClass]
    public class UnitAttendanceTests
    {
        [TestMethod]
        public void TheProgramReportsLeaveOutOtherUnitsMembersAtAGroupEventOnly()
        {
            var members = new[] { "N1", "N2", "N3", "N9" }.Select(n => new MemberListModel { id = "id" + n, member_number = n }).ToList();
            GetEventResultModel Recorded(string inviteeType)
            {
                Attendance_Members[] People(params string[] numbers) => numbers.Select(n => new Attendance_Members { id = "id" + n, member_number = n }).ToArray();
                return new GetEventResultModel
                {
                    invitees = new[] { new Invitee { invitee_type = inviteeType } },
                    attendance = new Attendance
                    {
                        attendee_members = People("N1", "X1"), participant_members = People("X2", "N2"), assistant_members = People("N3", "X3"), leader_members = People("X4", "N9")
                    }
                };
            }
            string[] Numbers(Attendance? a) => a!.attendee_members.Concat(a.participant_members).Concat(a.assistant_members).Concat(a.leader_members).Select(p => p.member_number).ToArray();

            var group = Recorded("group");
            CollectionAssert.AreEqual(new[] { "N1", "N2", "N3", "N9" }, Numbers(UnitAttendance.Of(group, members)));
            // the event itself is not changed, as other pages may use it
            Assert.AreEqual(8, Numbers(group.attendance).Length);
            Assert.AreEqual(8, Numbers(UnitAttendance.Of(Recorded("unit"), members)).Length);
            Assert.IsNull(UnitAttendance.Of(null, members));
        }
    }
}
