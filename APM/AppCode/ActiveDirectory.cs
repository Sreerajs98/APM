using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.DirectoryServices;
using System.Data;
using AppCode;

namespace AppCode
{
    class ActiveDirectory
    {
        public string DisplayName = "";
        string EmailId = "";
        string Department = "";

        public string pUserName = ""; //local txt file
        public string pPassword = "";
        public string pDomain = "";

        public static string MySplkey = "b14ca5898a4e4133bbce2eg2015a1916";

        public DataTable FullData = new DataTable();
       
        //single user's all data
        public string[] GetADData(string currentUser)
        {
            pUserName = Prm_EncryptionDecryption.Prm_Pass.DecryptString(MySplkey, "LBOhnpmn4YOcAKH5IYCJyDbgAkY6v0vNEjDdlXCQOA8=");
            pPassword = Prm_EncryptionDecryption.Prm_Pass.DecryptString(MySplkey, "KG9pNEGlmt9rLXKE7WOhoA==");
            pDomain = Prm_EncryptionDecryption.Prm_Pass.DecryptString(MySplkey, "jaq6a6/YR0nFwElJJHsjMg==");

            string[] ReturnVal = new string[12];           

            DirectoryEntry DirectoryEntry = new DirectoryEntry("LDAP://" + pDomain, pUserName, pPassword, AuthenticationTypes.Secure);
            DirectorySearcher DirectorySearcher = new DirectorySearcher(DirectoryEntry);

            string query = "(&(&(objectCategory=person)(objectClass=user)(sAMAccountName=" + currentUser + ")))";//(objectClass=user) //  (!(!memberOf=*))

            DirectorySearcher.SearchScope = SearchScope.Subtree;
            DirectorySearcher.ReferralChasing = ReferralChasingOption.All;
            DirectorySearcher.Filter = query;

            try
            {
                foreach (SearchResult sResultSet in DirectorySearcher.FindAll())
                {
                    ReturnVal[0] = GetProperty(sResultSet, "employeenumber");
                    ReturnVal[1] = GetProperty(sResultSet, "name");
                    ReturnVal[2] = GetProperty(sResultSet, "title");
                    ReturnVal[3] = GetProperty(sResultSet, "department");
                    ReturnVal[4] = GetProperty(sResultSet, "manager");
                    ReturnVal[5] = GetProperty(sResultSet, "mail");
                    ReturnVal[6] = GetProperty(sResultSet, "initials");
                    ReturnVal[7] = GetProperty(sResultSet, "userAccountControl");
                    ReturnVal[8] = GetProperty(sResultSet, "distinguishedName");    //""CN=Pramod Maharajan,OU=Engineering,OU=UAE,OU=Domain Users,DC=acero,DC=ae"

                    ReturnVal[9] = GetProperty(sResultSet, "info");
                    ReturnVal[10] = GetProperty(sResultSet, "givenName");
                    ReturnVal[11] = GetProperty(sResultSet, "sn");

                }
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }

            return ReturnVal;
        }

        //user's provided propertyvalue' data.
        protected string getFromAD(string currentUser, string propertyValue)
        {
            string ReturnVal = "";

            string userName = "";
            string Password = "";
            string domain = "";

            DirectoryEntry DirectoryEntry = new DirectoryEntry("LDAP://" + domain, userName, Password, AuthenticationTypes.Secure);
            DirectorySearcher DirectorySearcher = new DirectorySearcher(DirectoryEntry);

            string query = "(&(&(objectCategory=person)(objectClass=user)(memberOf=CN=,OU=-Mail/Distribution Groups,OU=,DC=,DC=ae) ))";//(objectClass=user) //  (!(!memberOf=*))


            DirectorySearcher.SearchScope = SearchScope.Subtree;
            DirectorySearcher.ReferralChasing = ReferralChasingOption.All;
            DirectorySearcher.Filter = query;

            try
            {
                DirectorySearcher.Filter = ("(sAMAccountName=" + currentUser + ")");
                SearchResult result = DirectorySearcher.FindOne();
                string displayNameFull = result.Properties[propertyValue][0].ToString();
                string[] FirstName = displayNameFull.Split(new char[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
                string displayName = FirstName[0].ToUpper();

                ReturnVal = displayName;

            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
            }

            return ReturnVal;

        }

        //all employee data to datatable
        public void GetAllEmployeeData()
        {
            string userName = "";
            string Password = "";
            string domain = "";

            DirectoryEntry DirectoryEntry = new DirectoryEntry("LDAP://" + domain, userName, Password, AuthenticationTypes.Secure);
            DirectorySearcher DirectorySearcher = new DirectorySearcher(DirectoryEntry);

            string query = "(&(&(objectCategory=person)(objectClass=user)(memberOf=*,OU=Domain Users,DC=acero,DC=ae) ))";//(objectClass=user) //  (!(!memberOf=*))

            ///

            DirectorySearcher.SearchScope = SearchScope.Subtree;
            DirectorySearcher.ReferralChasing = ReferralChasingOption.All;
            DirectorySearcher.Filter = query;

            DirectorySearcher.PropertiesToLoad.Add("cn");
            DirectorySearcher.PropertiesToLoad.Add("givenName");
            DirectorySearcher.PropertiesToLoad.Add("initials");
            DirectorySearcher.PropertiesToLoad.Add("sn");
            DirectorySearcher.PropertiesToLoad.Add("title");
            DirectorySearcher.PropertiesToLoad.Add("company");
            DirectorySearcher.PropertiesToLoad.Add("st");
            DirectorySearcher.PropertiesToLoad.Add("l");
            DirectorySearcher.PropertiesToLoad.Add("co");
            DirectorySearcher.PropertiesToLoad.Add("manager");
            DirectorySearcher.PropertiesToLoad.Add("telephoneNumber");
            DirectorySearcher.PropertiesToLoad.Add("otherTelephone");
            DirectorySearcher.PropertiesToLoad.Add("facsimileTelephoneNumber");
            DirectorySearcher.PropertiesToLoad.Add("mobile");
            DirectorySearcher.PropertiesToLoad.Add("mail");
            DirectorySearcher.PropertiesToLoad.Add("userAccountControl");
            DirectorySearcher.PropertiesToLoad.Add("whenCreated");
            DirectorySearcher.PropertiesToLoad.Add("whenChanged");
            DirectorySearcher.PropertiesToLoad.Add("distinguishedName");
            DirectorySearcher.PropertiesToLoad.Add("info");

            //dr["SID"] = oUserPrincipal.Sid.Value;
            //dr["DateCreated"] = dateCreated;
            //dr["DateModified"] = dateChanged;

            //DirectorySearcher.Filter = "(objectClass=organizationalUnit)";
            //DirectorySearcher.SearchScope = SearchScope.Subtree;

            //DirectorySearcher.Sort = new SortOption("name",
            //                                    SortDirection.Ascending);
            //DirectorySearcher.PageSize = 512;
            //DirectorySearcher.PropertiesToLoad.AddRange(new string[] { "name", "Path", "displayname", "samaccountname", "mail" });


            //DirectorySearcher.Filter = ("(sAMAccountName=" + currentUser + ")");
            //SearchResult result = DirectorySearcher.FindOne();

            FullData.Columns.Add("cn");
            FullData.Columns.Add("givenName");
            FullData.Columns.Add("initials");
            FullData.Columns.Add("sn");
            FullData.Columns.Add("title");
            FullData.Columns.Add("company");
            FullData.Columns.Add("st");
            FullData.Columns.Add("l");
            FullData.Columns.Add("co");
            FullData.Columns.Add("manager");
            FullData.Columns.Add("telephoneNumber");
            FullData.Columns.Add("otherTelephone");
            FullData.Columns.Add("facsimileTelephoneNumber");
            FullData.Columns.Add("mobile");
            FullData.Columns.Add("mail");
            FullData.Columns.Add("userAccountControl");
            FullData.Columns.Add("whenCreated");
            FullData.Columns.Add("whenChanged");
            FullData.Columns.Add("distinguishedName");
            FullData.Columns.Add("info");

            foreach (SearchResult sResultSet in DirectorySearcher.FindAll())
            {
                //string test = GetProperty(sResultSet, "initials");

                //if (test.Trim() != "")
                {
                    FullData.Rows.Add();
                    FullData.Rows[FullData.Rows.Count - 1][0] = GetProperty(sResultSet, "cn");
                    FullData.Rows[FullData.Rows.Count - 1][1] = GetProperty(sResultSet, "givenName");
                    FullData.Rows[FullData.Rows.Count - 1][2] = GetProperty(sResultSet, "initials");
                    FullData.Rows[FullData.Rows.Count - 1][3] = GetProperty(sResultSet, "sn");
                    FullData.Rows[FullData.Rows.Count - 1][4] = GetProperty(sResultSet, "title");
                    FullData.Rows[FullData.Rows.Count - 1][5] = GetProperty(sResultSet, "company");
                    FullData.Rows[FullData.Rows.Count - 1][6] = GetProperty(sResultSet, "st");
                    FullData.Rows[FullData.Rows.Count - 1][7] = GetProperty(sResultSet, "l");
                    FullData.Rows[FullData.Rows.Count - 1][8] = GetProperty(sResultSet, "co");
                    FullData.Rows[FullData.Rows.Count - 1][9] = GetProperty(sResultSet, "manager");
                    FullData.Rows[FullData.Rows.Count - 1][10] = GetProperty(sResultSet, "telephoneNumber");
                    FullData.Rows[FullData.Rows.Count - 1][11] = GetProperty(sResultSet, "otherTelephone");
                    FullData.Rows[FullData.Rows.Count - 1][12] = GetProperty(sResultSet, "facsimileTelephoneNumber");
                    FullData.Rows[FullData.Rows.Count - 1][13] = GetProperty(sResultSet, "mobile");
                    FullData.Rows[FullData.Rows.Count - 1][14] = GetProperty(sResultSet, "mail");
                    FullData.Rows[FullData.Rows.Count - 1][15] = GetProperty(sResultSet, "userAccountControl");
                    FullData.Rows[FullData.Rows.Count - 1][16] = GetProperty(sResultSet, "whenCreated");
                    FullData.Rows[FullData.Rows.Count - 1][17] = GetProperty(sResultSet, "whenChanged");
                    FullData.Rows[FullData.Rows.Count - 1][18] = GetProperty(sResultSet, "distinguishedName");
                    FullData.Rows[FullData.Rows.Count - 1][19] = GetProperty(sResultSet, "info");
                }  
            }
        }

        //current user's manager and his entire reporting employees
        public string GetManagerData(string currentUser)
        {
            string ReturnVal = getFromAD(currentUser, "manager");

            _GetAllEmployeeData(ReturnVal);

            return ReturnVal;
        }

        protected void _GetAllEmployeeData(string managerDet)
        {
            string userName = "";
            string Password = "";
            string domain = "";

            DirectoryEntry DirectoryEntry = new DirectoryEntry("LDAP://" + domain, userName, Password, AuthenticationTypes.Secure);
            DirectorySearcher DirectorySearcher = new DirectorySearcher(DirectoryEntry);

           

            string query = "(&(&(&(objectCategory=person)(cn=*) (initials=*) (manager=" + managerDet + " ) )))";  //(objectClass=user) // (!(!memberOf=*))

            DirectorySearcher.SearchScope = SearchScope.Subtree;
            DirectorySearcher.ReferralChasing = ReferralChasingOption.All;
            DirectorySearcher.Filter = query;

            DirectorySearcher.PropertiesToLoad.Add("cn");
            DirectorySearcher.PropertiesToLoad.Add("givenName");
            DirectorySearcher.PropertiesToLoad.Add("sAMAccountName");
            DirectorySearcher.PropertiesToLoad.Add("initials");
            DirectorySearcher.PropertiesToLoad.Add("sn");
            DirectorySearcher.PropertiesToLoad.Add("title");
            DirectorySearcher.PropertiesToLoad.Add("company");
            DirectorySearcher.PropertiesToLoad.Add("st");
            DirectorySearcher.PropertiesToLoad.Add("l");
            DirectorySearcher.PropertiesToLoad.Add("co");
            DirectorySearcher.PropertiesToLoad.Add("manager");
            DirectorySearcher.PropertiesToLoad.Add("telephoneNumber");
            DirectorySearcher.PropertiesToLoad.Add("otherTelephone");
            DirectorySearcher.PropertiesToLoad.Add("facsimileTelephoneNumber");
            DirectorySearcher.PropertiesToLoad.Add("mobile");
            DirectorySearcher.PropertiesToLoad.Add("mail");
            DirectorySearcher.PropertiesToLoad.Add("userAccountControl");
            DirectorySearcher.PropertiesToLoad.Add("whenCreated");
            DirectorySearcher.PropertiesToLoad.Add("whenChanged");
            DirectorySearcher.PropertiesToLoad.Add("distinguishedName");
            DirectorySearcher.PropertiesToLoad.Add("info");

            //dr["SID"] = oUserPrincipal.Sid.Value;
            //dr["DateCreated"] = dateCreated;
            //dr["DateModified"] = dateChanged;

            //DirectorySearcher.Filter = "(objectClass=organizationalUnit)";
            //DirectorySearcher.SearchScope = SearchScope.Subtree;

            //DirectorySearcher.Sort = new SortOption("name",
            //                                    SortDirection.Ascending);
            //DirectorySearcher.PageSize = 512;
            //DirectorySearcher.PropertiesToLoad.AddRange(new string[] { "name", "Path", "displayname", "samaccountname", "mail" });


            //DirectorySearcher.Filter = ("(sAMAccountName=" + currentUser + ")");
            //SearchResult result = DirectorySearcher.FindOne();

            FullData.Columns.Add("cn");
            FullData.Columns.Add("givenName");
            FullData.Columns.Add("sAMAccountName");
            FullData.Columns.Add("initials");
            FullData.Columns.Add("sn");
            FullData.Columns.Add("title");
            FullData.Columns.Add("company");
            FullData.Columns.Add("st");
            FullData.Columns.Add("l");
            FullData.Columns.Add("co");
            FullData.Columns.Add("manager");
            FullData.Columns.Add("telephoneNumber");
            FullData.Columns.Add("otherTelephone");
            FullData.Columns.Add("facsimileTelephoneNumber");
            FullData.Columns.Add("mobile");
            FullData.Columns.Add("mail");
            FullData.Columns.Add("userAccountControl");
            FullData.Columns.Add("whenCreated");
            FullData.Columns.Add("whenChanged");
            FullData.Columns.Add("distinguishedName");
            FullData.Columns.Add("info");

            foreach (SearchResult sResultSet in DirectorySearcher.FindAll())
            {
                //string test = GetProperty(sResultSet, "initials");

                //if (test.Trim() != "")
                {
                    FullData.Rows.Add();
                    FullData.Rows[FullData.Rows.Count - 1][0] = GetProperty(sResultSet, "cn");
                    FullData.Rows[FullData.Rows.Count - 1][1] = GetProperty(sResultSet, "givenName");
                    FullData.Rows[FullData.Rows.Count - 1][2] = GetProperty(sResultSet, "sAMAccountName");
                    FullData.Rows[FullData.Rows.Count - 1][3] = GetProperty(sResultSet, "initials");
                    FullData.Rows[FullData.Rows.Count - 1][4] = GetProperty(sResultSet, "sn");
                    FullData.Rows[FullData.Rows.Count - 1][5] = GetProperty(sResultSet, "title");
                    FullData.Rows[FullData.Rows.Count - 1][6] = GetProperty(sResultSet, "company");
                    FullData.Rows[FullData.Rows.Count - 1][7] = GetProperty(sResultSet, "st");
                    FullData.Rows[FullData.Rows.Count - 1][8] = GetProperty(sResultSet, "l");
                    FullData.Rows[FullData.Rows.Count - 1][9] = GetProperty(sResultSet, "co");
                    FullData.Rows[FullData.Rows.Count - 1][10] = GetProperty(sResultSet, "manager");
                    FullData.Rows[FullData.Rows.Count - 1][11] = GetProperty(sResultSet, "telephoneNumber");
                    FullData.Rows[FullData.Rows.Count - 1][12] = GetProperty(sResultSet, "otherTelephone");
                    FullData.Rows[FullData.Rows.Count - 1][13] = GetProperty(sResultSet, "facsimileTelephoneNumber");
                    FullData.Rows[FullData.Rows.Count - 1][14] = GetProperty(sResultSet, "mobile");
                    FullData.Rows[FullData.Rows.Count - 1][15] = GetProperty(sResultSet, "mail");
                    FullData.Rows[FullData.Rows.Count - 1][16] = GetProperty(sResultSet, "userAccountControl");
                    FullData.Rows[FullData.Rows.Count - 1][17] = GetProperty(sResultSet, "whenCreated");
                    FullData.Rows[FullData.Rows.Count - 1][18] = GetProperty(sResultSet, "whenChanged");
                    FullData.Rows[FullData.Rows.Count - 1][19] = GetProperty(sResultSet, "distinguishedName");
                    FullData.Rows[FullData.Rows.Count - 1][20] = GetProperty(sResultSet, "info");
                }
            }
        }

        protected string GetProperty(SearchResult searchResult, string PropertyName)
        {
            if (searchResult.Properties.Contains(PropertyName))
            {
                return searchResult.Properties[PropertyName][0].ToString();
            }
            else
            {
                return string.Empty;
            }
        }

    }
}
