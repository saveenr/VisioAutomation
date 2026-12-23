namespace VisioScripting
{
    // The values must be distinct bits. Without them RequireApplication is 0, so CommandTarget cannot see it
    // and a command run with no application fails later with a null reference (#318).
    [System.Flags]
    internal enum CommandTargetFlags
    {
        RequireApplication = 1,
        RequireDocument = 2,
        RequirePage = 4
    }
}