using Topo.Model.Members;

namespace TopoReportFunctionTest
{
    [TestClass]
    public class ProfileNameTests
    {
        [TestMethod]
        [DataRow("Ben Sample", "Ben", "Sample")]
        [DataRow("Ben Van Sample", "Ben", "Van Sample")]
        [DataRow("Ben van der Sample", "Ben", "van der Sample")]
        [DataRow("Ben  Sample ", "Ben", "Sample")]
        [DataRow("Ben", "Ben", "")]
        [DataRow(null, "", "")]
        public void ASurnameKeepsItsSpaces(string? name, string first, string last) => Assert.AreEqual((first, last), ProfileName.Split(name));
    }
}
