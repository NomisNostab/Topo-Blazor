using Newtonsoft.Json;
using Topo.Model.Approvals;

namespace TopoReportFunctionTest
{
    // When an award submission counts as presented on the Approvals page
    [TestClass]
    public class ApprovalsPresentedTests
    {
        private static Actioned_By Read(string json) => JsonConvert.DeserializeObject<Actioned_By>(json)!;

        [TestMethod]
        [DataRow("awarded")]
        [DataRow("Awarded")]
        public void AnAwardIsPresentedOnTheDateItWasAwarded(string outcome)
        {
            var action = new Actioned_By { member_id = "anyone", outcome = outcome, time = new DateTime(2026, 12, 20, 9, 0, 0), date_awarded = "2026-12-12" };
            Assert.IsTrue(action.IsAwarded());
            Assert.AreEqual(new DateTime(2026, 12, 12), action.PresentedDate());
        }

        [TestMethod]
        public void WithNoDateAwardedItIsWhenItWasRecorded()
        {
            var action = Read("{\"member_id\":\"anyone\",\"outcome\":\"awarded\",\"time\":\"2026-12-20T09:00:00\"}");
            Assert.AreEqual(new DateTime(2026, 12, 20, 9, 0, 0), action.PresentedDate());
        }

        [TestMethod]
        [DataRow("approved")]
        [DataRow("rejected")]
        [DataRow("")]
        public void AnythingElseIsNotPresented(string outcome)
        {
            var action = new Actioned_By { member_id = "anyone", outcome = outcome, time = new DateTime(2026, 12, 20), date_awarded = "2026-12-12" };
            Assert.IsFalse(action.IsAwarded());
            Assert.IsNull(action.PresentedDate());
        }
    }
}
