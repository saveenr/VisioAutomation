namespace VTest.PowerShell
{
    // A new empty folder that is deleted with everything in it when disposed.
    public sealed class TempFolder : System.IDisposable
    {
        private readonly string _path;

        public TempFolder()
        {
            this._path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                "vtest_" + System.Guid.NewGuid().ToString("N"));
            System.IO.Directory.CreateDirectory(this._path);
        }

        public string File(string name)
        {
            return System.IO.Path.Combine(this._path, name);
        }

        public void Dispose()
        {
            System.IO.Directory.Delete(this._path, true);
        }
    }
}
