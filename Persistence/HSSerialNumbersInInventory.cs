using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;

using Ice.Core;
using Erp.BO;
using Erp.Proxy.BO;
using Ice.Lib.Framework;
using Ice.Adapters;
using Ice.BO;
using HorizonScientific;
using System.IO;
using SpreadsheetLight;
using SpreadsheetLight.Charts;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Spreadsheet;
using Erp.Tablesets;
using Ice.Lib.Customization.Dialogs;
using Erp.Common.ContractInterfaces;


namespace HorizonScientific
{
    public class HSSerialNumbersInInventory
    {
        #region Constructors

        public HSSerialNumbersInInventory(DataRow oDataRow)
        {
            if (oDataRow["Part_Company"] != DBNull.Value)
            {
                m_sCompany = (string)oDataRow["Part_Company"];
            }
            if (oDataRow["Part_PartNum"] != DBNull.Value)
            {
                m_sPartNum = (string)oDataRow["Part_PartNum"];
            }
            if (oDataRow["Part_TypeCode"] != DBNull.Value)
            {
                m_sTypeCode = (string)oDataRow["Part_TypeCode"];
            }
            if (oDataRow["Part_TrackSerialNum"] != DBNull.Value)
            {
                m_bTrackSerialNum = (bool)oDataRow["Part_TrackSerialNum"];
            }
            if (oDataRow["SerialNo_SNStatus"] != DBNull.Value)
            {
                m_sSerialNumberStatus = (string)oDataRow["SerialNo_SNStatus"];
            }
            if (oDataRow["SerialNo_SerialNumber"] != DBNull.Value)
            {
                m_sSerialNumber = (string)oDataRow["SerialNo_SerialNumber"];
            }
            if (oDataRow["SerialNo_CreateDate"] != DBNull.Value)
            {
                m_dtCreateDate = (DateTime)oDataRow["SerialNo_CreateDate"];
            }
        }

        #endregion

        #region Methods
        #endregion

        #region Properties
        public string Company
        {
            get { return m_sCompany; }
        }

        public string PartNum
        {
            get { return m_sPartNum; }
        }

        public string TypeCode
        {
            get { return m_sTypeCode; }
        }

        public bool TrackSerialNum
        {
            get { return m_bTrackSerialNum; }
        }


        public string SerialNumberStatus
        {
            get { return m_sSerialNumberStatus; }
        }

        public string SerialNumber
        {
            get { return m_sSerialNumber; }
        }

        public DateTime CreateDate
        {
            get { return m_dtCreateDate; }
        }

        #endregion

        #region Data Members

        private string m_sCompany;
        private string m_sPartNum;
        private string m_sTypeCode;
        private bool m_bTrackSerialNum;
        private string m_sSerialNumberStatus;
        private string m_sSerialNumber;
        private DateTime m_dtCreateDate;

        #endregion
    }
}
