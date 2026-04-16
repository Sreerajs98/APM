using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Threading.Tasks;

namespace APM
{
    public class Impersonation
    {
        private static System.Security.Principal.WindowsImpersonationContext cntxt = null;

        public static void Start()
        {
            try
            {
                cntxt = APM.Impersonator.ImpersonateUser("fas", "acero", "F@Le5m$nuA2");
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }
        }
        public static void StartWithAdmin()
        {
            try
            {
                cntxt = APM.Impersonator.ImpersonateUser("administrator", "acero", "Pr0tect10n");
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }
        }
        public static void Stop()
        {
            try
            {
                //System.Security.Principal.WindowsImpersonationContext cntxt = null;
                //cntxt = Utils.Impersonator.ImpersonateUser("mbsadmin", "", "mbsadm1n");
                cntxt.Undo();
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }

        }

    }
}
