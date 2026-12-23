using SMA = System.Management.Automation;

namespace VisioPowerShell.Commands
{
    public class VisioCmdlet : SMA.Cmdlet
    {
        // this static _client variable is what allows
        // the various visiops cmdlets to share state (for example
        // to share which instance of Visio they are attached to)
        // 
        // To prevent confustion this should be the only static 
        // variable defined in VisioPS
        private static VisioScripting.Client _client;

        // Attached Visio Application represents the Visio instance
        //
        // that will be used for the cmdlet
        // NOTE that there are three cases - all are valid - to think about:
        // AttachedApplication = null
        // AttachedApplication != null && it is a usable instance
        // AttachedApplication != null && it is an unusable instance. For example
        //                     it might have been manually deleted

        public VisioScripting.Client Client
        {
            get
            {
                // The first cmdlet creates the client; later cmdlets share it

                if (VisioCmdlet._client == null)
                {
                    VisioCmdlet._client = new VisioScripting.Client(null, new VisioPsClientContext(this));
                }

                // Must always setup the client output. If we do this only once per new client,
                // messages keep going to the first cmdlet, which has finished: they ignore the
                // running cmdlet's -Verbose and -WarningAction (#315), and writing objects fails with
                //
                //    "The WriteObject and WriteError methods cannot be
                //     called from outside the overrides of the BeginProcessing
                //     ProcessRecord, and EndProcessing methods, and only
                //     from that same thread."

                ((VisioPsClientContext)VisioCmdlet._client.ClientContext).SetCurrentCmdlet(this);
                return VisioCmdlet._client;
            }
        }


        // Reports a terminating error through the PowerShell error system, so it
        // propagates regardless of $ErrorActionPreference and carries a stable
        // FullyQualifiedErrorId and ErrorCategory. The original exception is
        // preserved as ErrorRecord.Exception so catch-by-type keeps working.
        // Only valid inside BeginProcessing, ProcessRecord and EndProcessing.
        protected void ThrowError(
            System.Exception exc,
            string error_id,
            SMA.ErrorCategory category,
            object target = null)
        {
            this.ThrowTerminatingError(new SMA.ErrorRecord(exc, error_id, category, target));
        }

        public void WriteVerbose(string fmt, params object[] items)
        {
            string s = string.Format(fmt, items);
            base.WriteVerbose(s);
        }

        protected void NewAppIfNeeded()
        {
            if (!this.Client.Application.HasApplication)
            {
                this.Client.Application.NewApplication();
            }
            else
            {
                if (!this.Client.Application.ValidateApplication())
                {
                    this.Client.Application.NewApplication();
                }
            }
        }


    }
}