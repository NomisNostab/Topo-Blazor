namespace Topo.Model.Members
{
    // members/groups/{id}/members: unlike a unit's list, a member can be in several units or none
    public class GetGroupMembersResultModel
    {
        public List<GroupMember> results { get; set; } = new List<GroupMember>();
    }

    public class GroupMember
    {
        public string id { get; set; } = "";
        public string member_number { get; set; } = "";
        public string status { get; set; } = "";
        public string role { get; set; } = "";
        public string date_of_birth { get; set; } = "";
        public GroupMemberUnit[] units { get; set; } = new GroupMemberUnit[0];
    }

    public class GroupMemberUnit
    {
        public string id { get; set; } = "";
        public string name { get; set; } = "";
        public string duty { get; set; } = "";
        public Group? group { get; set; }
    }
}
