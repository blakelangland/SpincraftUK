using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;
using System.IO;

using Ice.Core;
using Erp.BO;
using Erp.Proxy.BO;
using Ice.Lib.Framework;
using Ice.Adapters;
using Ice.BO;
using Erp.Adapters;
using Ice.Tablesets;

using SpreadsheetLight;
namespace HorizonScientific
{
    public class HSUser
    {
        #region Constructors

        public HSUser(DataRow oDataRow)
        {
            m_sUserId = (string)oDataRow["UserFile_DcdUserID"];
            if ((oDataRow["EmpBasic_EmpID"] != DBNull.Value) && (string.IsNullOrEmpty((string)oDataRow["EmpBasic_EmpID"]) == false))
            {
                m_sEmployeeId = (string)oDataRow["EmpBasic_EmpID"];
            }
            if ((oDataRow["UserFile_Name"] != DBNull.Value) && (string.IsNullOrEmpty((string)oDataRow["UserFile_Name"]) == false))
            {
                m_sName = (string)oDataRow["UserFile_Name"];
            }
            if ((oDataRow["UserFile_EMailAddress"] != DBNull.Value) && (string.IsNullOrEmpty((string)oDataRow["UserFile_EMailAddress"]) == false))
            {
                m_sEmail = (string)oDataRow["UserFile_EMailAddress"];
            }
            if (oDataRow["UserFile_UserDisabled"] != DBNull.Value)
            {
                m_bDisabled = (bool)oDataRow["UserFile_UserDisabled"];
            }
            if ((oDataRow["UserFile_GroupList"] != DBNull.Value) && (string.IsNullOrEmpty((string)oDataRow["UserFile_GroupList"]) == false))
            {
                string sTmp = (string)oDataRow["UserFile_GroupList"];
                m_oGroups.AddRange(sTmp.Split('~'));
            }
            if (oDataRow["UserFile_SecurityMgr"] != DBNull.Value)
            {
                m_bSecurityManager = (bool)oDataRow["UserFile_SecurityMgr"];
            }
            if ((oDataRow["EmpBasic_SupervisorID"] != DBNull.Value) && (string.IsNullOrEmpty((string)oDataRow["EmpBasic_SupervisorID"]) == false))
            {
                m_sSupervisorEmployeeId = (string)oDataRow["EmpBasic_SupervisorID"];
            }
        }

        #endregion

        #region Methods

        public static bool Initialize(Session oSession)
        {
            bool bSuccess = true;

            //****Set a parameter Value***** 
            Ice.Proxy.BO.DynamicQueryImpl oDynamicQuery = WCFServiceSupport.CreateImpl<Ice.Proxy.BO.DynamicQueryImpl>(oSession, Ice.Proxy.BO.DynamicQueryImpl.UriPath);
            QueryExecutionDataSet oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_LIST_ALL_USERS);
            oQueryExecutionDataSet.ExecutionParameter.Clear();
            DataSet oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_LIST_ALL_USERS, oQueryExecutionDataSet);

            // clear out anything in our list
            g_oHSUsers.Clear();
            foreach (DataRow oRow in oDataSet.Tables[0].Rows)
            {
                g_oHSUsers.Add(new HSUser(oRow));
            }

            return bSuccess;
        }

        static public void PerformValidation(string sTmpFileDirectory)
        {
            // get the file name
            DateTime dtToday = DateTime.Now;
            string sDate = dtToday.Month.ToString() + "-" + dtToday.Day.ToString() + "-" + dtToday.Year.ToString();
            string sDestinationFileName = sTmpFileDirectory + "\\-EmployeeSetupReport-" + sDate + ".xlsx";

            // if the file is already there then get rid of it as we are reprocessing for some reason
            if (File.Exists(sDestinationFileName) == true)
            {
                try
                {
                    File.Delete(sDestinationFileName);
                }
                catch (Exception)
                {
                    // we will ingore this if we cannot delete the file
                }
            }

            HSUser oServiceAccount = HSUser.GetUserById(HSUser.SPINCRAFT_SERVICE_ACCOUNT_ID);

            //////////List<string> oToAddresses = HSUser.GetEmailsForUsersInGroup(HSUser.REPORT_ON_EMPLOYEE_SETUP_ISSUES);
            //////////oToAddresses.Add(HSUser.HORIZON_ROOT_USER);

            //////////SLDocument oSLDocument = new SLDocument();
            //////////bool bFirstWorksheet = true;
        }

        public static List<HSUser> GetUsersInGroup(string sGroup)
        {
            List<HSUser> oUsersInGroup = new List<HSUser>();
            oUsersInGroup = g_oHSUsers.Where(oItem => oItem.m_oGroups.Contains(sGroup) && oItem.m_bDisabled == false).ToList();
            return oUsersInGroup;
        }

        public static List<string> GetEmailsForUsersInGroup(string sGroup)
        {
            List<string> oEmailAddresses = new List<string>();
            List<HSUser> oUsersInGroup = GetUsersInGroup(sGroup);
            oEmailAddresses = oUsersInGroup.Where(oItem => string.IsNullOrEmpty(oItem.Email) == false).Select(oItem => oItem.Email).ToList();
            return oEmailAddresses;
        }

        public static List<string> GetEmailsForUsersInGroup(List<string> oCurrentEmails, string sGroup)
        {
            List<HSUser> oUsersInGroup = GetUsersInGroup(sGroup);
            List<string> oTmpEmails = oUsersInGroup.Select(oItem => oItem.Email).ToList();
            foreach (string sTmpEmail in oTmpEmails)
            {
                if (string.IsNullOrEmpty(sTmpEmail) == false)
                {
                    if (oCurrentEmails.Contains(sTmpEmail) == false)
                    {
                        oCurrentEmails.Add(sTmpEmail);
                    }
                }
            }
            return oCurrentEmails;
        }

        public static string GetEmailForUser(string sUserId)
        {
            string sEmailAddress = string.Empty;
            HSUser oUser = GetUserById(sUserId);
            if (oUser != null)
            {
                sEmailAddress = oUser.Email;
            }
            return sEmailAddress;
        }

        public static List<string> GetEmailForUser(List<string> oCurrentEmails, string sUserId)
        {
            HSUser oUser = GetUserById(sUserId);
            if ((oUser != null) && (string.IsNullOrEmpty(oUser.Email) == false))
            {
                if (oCurrentEmails.Contains(oUser.Email) == false)
                {
                    oCurrentEmails.Add(oUser.Email);
                }
            }
            return oCurrentEmails;
        }

        public static HSUser GetUserById(string sUserId)
        {
            // sometimes we pass in the employee Id or supervisor Id and these are not exact matches
            // due to the 8 character limitation so we see if it mostly matches
            HSUser oUser = null;
            if (string.IsNullOrEmpty(sUserId) == false)
            {
                oUser = g_oHSUsers.FirstOrDefault(oItem => oItem.m_sUserId.IndexOf(sUserId) != -1);
            }
            return oUser;
        }

        public static HSUser GetSupervisor(string sUserId)
        {
            HSUser oSupervisor = null;
            HSUser oCurrentUser = GetUserById(sUserId);
            if (oCurrentUser != null)
            {
                oSupervisor = g_oHSUsers.FirstOrDefault(oItem => string.Compare(oItem.EmployeeId, oCurrentUser.SupervisorEmployeeId, true) == 0);
            }
            return oSupervisor;
        }

        #endregion

        #region Properties

        public static List<HSUser> HSUsers
        {
            get { return g_oHSUsers; }
        }

        public string UserId
        {
            get { return m_sUserId; }
        }
        public string EmployeeId
        {
            get { return m_sEmployeeId; }
        }
        public string Name
        {
            get { return m_sName; }
        }
        public string Email
        {
            get { return m_sEmail; }
        }
        public bool Disabled
        {
            get { return m_bDisabled; }
        }
        public bool SecurityManager
        {
            get { return m_bSecurityManager; }
        }
        public string SupervisorEmployeeId
        {
            get { return m_sSupervisorEmployeeId; }
        }

        #endregion

        #region Data Members

        private static List<HSUser> g_oHSUsers = new List<HSUser>();

        private string m_sUserId;
        private string m_sEmployeeId;
        private string m_sName;
        private string m_sEmail;
        private bool m_bDisabled;
        private List<string> m_oGroups = new List<string>();
        private bool m_bSecurityManager;
        private string m_sSupervisorEmployeeId;

        // User Roles In Epicor
        public static string ACCOUNTING_AP = "ACCT AP";
        public static string REPORT_ON_POSITIVE_PAY = "POS_PAY";
        public static string PDM_INTEGRATION = "PDMINT";

        public static string REPORT_ON_EMPLOYEE_SETUP_ISSUES = "EMP_SETUP"; // reports on problems with employee setup
        public static string REPORT_ON_EMPLOYEES_CLOCKED_IN = "EMP_CLOCK"; // reports on problems with employee setup

        public static string REPORT_ON_JOB_ESTIMATES = "RPT_JOB_EST"; // reports on job estimates
        public static string REPORT_ON_PROCUREMENT_ISSUES = "RPT_PO"; // reports on any procurement issues
        public static string REPORT_ON_SO_ISSUES = "RPT_SO"; // reports on any sales order issues
        public static string REPORT_ON_PURCHASED_PART_ISSUES = "RPT_PART"; // reports on problems with purchased parts
        public static string REPORT_ON_MANUFACTURED_PART_ISSUES = "RPT_BOM"; // reports on problems with manufactured parts
        public static string REPORT_ON_JOBS = "RPT_JOBS"; // reports on job validation
        public static string REPORT_ON_SHIPPING = "RPT_SHIP"; // reports on shipping validation
        public static string REPORT_ON_RECEIVING = "RPT_RCPT"; // reports on receipt validation
        public static string REPORT_ON_QUOTES = "RPT_QUOTE"; // reports on quote validation
        public static string REPORTS_PARTS_IN_INSPECTION = "PART_INSP"; // reports on parts received still in inspection
        public static string REPORTS_PO_RECEIVE_ISSUES = "PO_RCV_ISSUE"; // reports on parts received issues

        public static string SPINCRAFT_SERVICE_ACCOUNT_ID => HSCredentialStore.Get(HSCredentialStore.Keys.SpincraftServiceAccountId);
        public static string SPINCRAFT_SERVICE_PASSWORD => HSCredentialStore.Get(HSCredentialStore.Keys.SpincraftServicePassword);

        // this person gets emailed for all emails sent from Epicor
        public static string SPINCRAFT_ROOT_USER = "blangland@horizonscientific.com";

        #endregion
    }
}
