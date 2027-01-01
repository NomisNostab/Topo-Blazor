namespace Topo.Model.Members
{
    // A profile has the whole name in one piece: the first word is the first name, and the rest is the surname, spaces and all
    public static class ProfileName
    {
        public static (string First, string Last) Split(string? name)
        {
            var words = (name ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
            return words.Length == 0 ? ("", "") : (words[0], string.Join(" ", words.Skip(1)));
        }
    }
}
