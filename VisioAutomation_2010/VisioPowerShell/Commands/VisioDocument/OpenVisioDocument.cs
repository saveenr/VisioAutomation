using SMA = System.Management.Automation;

namespace VisioPowerShell.Commands.VisioDocument
{
    [SMA.Cmdlet(SMA.VerbsCommon.Open, Nouns.VisioDocument)]
    public class OpenVisioDocument : VisioCmdlet
    {
        [SMA.Parameter(Position = 0, Mandatory = true)]
        [SMA.ValidateNotNullOrEmpty]
        public string Filename { get; set; }

        // Without this switch a drawing is opened as an unsaved copy, which leaves the file untouched (#317)
        [SMA.Parameter(Mandatory = false)]
        public SMA.SwitchParameter Original { get; set; }

        protected override void ProcessRecord()
        {
            this.NewAppIfNeeded();

            if (this.Original)
            {
                var doc = this.Client.Document.OpenOriginalDocument(OpenVisioDocument._resolve_path(this.Filename));
                this.WriteObject(doc);
            }
            else if (this.filename_is_stencil(this.Filename))
            {
                var doc = this.Client.Document.OpenStencilDocument(this.Filename);
                this.WriteObject(doc);                
            }
            else
            {
                var doc = this.Client.Document.OpenDocument(OpenVisioDocument._resolve_path(this.Filename));
                this.WriteObject(doc);                
            }
        }

        // .NET and Visio resolve a relative path against the folder of the process, which Set-Location does not
        // change. Use the PowerShell location, unless the file only exists in the process folder.
        private static string _resolve_path(string filename)
        {
            // no runspace: the cmdlet object was invoked directly, not by PowerShell
            if (System.IO.Path.IsPathRooted(filename) || SMA.Runspaces.Runspace.DefaultRunspace == null)
            {
                return filename;
            }

            // VisioCmdlet derives from Cmdlet, which has no SessionState, so ask PowerShell with a script
            var script = SMA.ScriptBlock.Create("(Get-Location -PSProvider FileSystem).ProviderPath");
            var location = (string)script.Invoke()[0].BaseObject;
            string path = System.IO.Path.Combine(location, filename);

            bool only_in_process_folder = !System.IO.File.Exists(path) && System.IO.File.Exists(filename);
            return only_in_process_folder ? filename : path;
        }

        public bool filename_is_stencil(string fname)
        {
            var ext = System.IO.Path.GetExtension(fname).ToLowerInvariant();
            return (ext == ".vss" || ext == ".vst" || ext == ".vssx" || ext == ".vstx");
        }
    }
}