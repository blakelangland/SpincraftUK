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
    public class HSCalculateInventoryAge
    {
        #region Constructors
        public HSCalculateInventoryAge()
        {
        }
        #endregion

        #region Methods
        public bool Initialize(Session oSession)
        {
            bool bSuccess = true;

            //****Set a parameter Value***** 
            Ice.Proxy.BO.DynamicQueryImpl oDynamicQuery = WCFServiceSupport.CreateImpl<Ice.Proxy.BO.DynamicQueryImpl>(oSession, Ice.Proxy.BO.DynamicQueryImpl.UriPath);

            // first we determine how much inventory we have on hand
            QueryExecutionDataSet oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_INVENTORY_AGE);
            oQueryExecutionDataSet.ExecutionParameter.Clear();
            DataSet oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_INVENTORY_AGE, oQueryExecutionDataSet);
            m_oAgeOfAllInventory.Clear();
            foreach (DataRow oRow in oDataSet.Tables[0].Rows)
            {
                HSInventoryAge oTmpInventoryAge = new HSInventoryAge(oRow);
                // we will filter out any zero or negative inventory
                if (oTmpInventoryAge.TotalOnHand > 0)
                {
                    m_oAgeOfAllInventory.Add(oTmpInventoryAge);
                }
            }

            oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_ALL_SERIAL_NUMBERS_IN_INVENTORY);
            oQueryExecutionDataSet.ExecutionParameter.Clear();
            oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_ALL_SERIAL_NUMBERS_IN_INVENTORY, oQueryExecutionDataSet);
            m_oAllSerialNumbers.Clear();
            foreach (DataRow oRow in oDataSet.Tables[0].Rows)
            {
                m_oAllSerialNumbers.Add(new HSSerialNumbersInInventory(oRow));
            }

            // we need to analyze purchased parts separately
            List<HSInventoryAge> oPurchasedParts = m_oAgeOfAllInventory.Where(oItem => (string.Compare(oItem.TypeCode, "P", true) == 0)).ToList();
            // we need to analyze manufactured parts separately
            List<HSInventoryAge> oManufacturedParts = m_oAgeOfAllInventory.Where(oItem => (string.Compare(oItem.TypeCode, "M", true) == 0)).ToList();

            // determin age for all purchased parts that are not serial tracked --
            // age for these parts is computed from receipts and may be tied to lot numbers if specified
            m_oPurchasedPartsNotSerialTracked = oPurchasedParts.Where(oItem => (oItem.TrackSerialNum == false)).ToList();
            // we get all receipts we need to account for purchased parts that are not lot or serial tracked
            GetReceiptsForPurchasedPartsNotSerialTracked(oSession);
            // we now have all the receipts we need to cover all the purchased parts on hand
            // that are not serial tracked. We can now compute the average age of all inventory
            // for this criteria
            foreach (HSInventoryAge oPartAge in m_oPurchasedPartsNotSerialTracked)
            {
                // pull the list of receipts by part number and lot number
                List<HSReceiptInTime> oReceiptsForPart = m_oReceiptsInTime.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0) && (string.Compare(oItem.LotNum, oPartAge.LotNum, true) == 0)).ToList();
                oPartAge.CalculateAverageAgeForNonSerialTrackedPurchasePartInventory(oReceiptsForPart);
            }

            // now we determine the age of all purchased parts that are serial tracked
            // age is computed by looking at the create date on the serial number
            m_oPurchasedPartsSerialTracked = oPurchasedParts.Where(oItem => (oItem.TrackSerialNum == true)).ToList();
            foreach (HSInventoryAge oPartAge in m_oPurchasedPartsSerialTracked)
            {
                // pull the list of serial numbers by part number
                List<HSSerialNumbersInInventory> oSerialNumbersForPart = m_oAllSerialNumbers.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0)).ToList();
                oPartAge.CalculateAverageAgeForSerialTrackedInventory(oSerialNumbersForPart);
            }

            // Get all manufactured parts that are not serially tracked
            m_oManufacturedPartsNotSerialTracked = oManufacturedParts.Where(oItem => (oItem.TrackSerialNum == false)).ToList();
            // for manufactured parts that are not serial tracked, we will look for the MFG-STK transactions
            GetManufactureToStockTransactionsForManufacturedPartsNotSerialTracked(oSession);
            // we can now compute the age of all manufactured parts that are not serial tracked
            // these will have MFG-STK transactions that can be used to determine the age
            foreach (HSInventoryAge oPartAge in m_oManufacturedPartsNotSerialTracked)
            {
                // pull the list of transactions by part number
                List<HSMfgToStockTransaction> oTransactionsForPart = m_oManufactureToStockTransactionsInTime.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0)).ToList();
                oPartAge.CalculateAverageAgeForNonSerialTrackedManufacturedPartInventory(oTransactionsForPart);
            }

            // now we determine the age of all manufactured parts that are serial tracked
            // age is computed by looking at the create date on the serial number
            m_oManufacturedPartsSerialTracked = oManufacturedParts.Where(oItem => (oItem.TrackSerialNum == true)).ToList();
            foreach (HSInventoryAge oPartAge in m_oManufacturedPartsSerialTracked)
            {
                // pull the list of serial numbers by part number
                List<HSSerialNumbersInInventory> oSerialNumbersForPart = m_oAllSerialNumbers.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0)).ToList();
                oPartAge.CalculateAverageAgeForSerialTrackedInventory(oSerialNumbersForPart);
            }

            return bSuccess;
        }

        public void CreateReport(string sArchiveFileDirectory, string sTmpFileDirectory, string sCompany, HSUser oRequestingUser)
        {
            #region Setup
            DateTime dtToday = DateTime.Now;
            string sDate = dtToday.Month.ToString() + "-" + dtToday.Day.ToString() + "-" + dtToday.Year.ToString();
            string sDestinationFileName = sTmpFileDirectory + "\\" + sCompany + "-InventoryAging-" + sDate + ".xlsx";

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
            List<string> oToAddresses = new List<string>();
            if (oRequestingUser != null)
            {
                // this report was requested by someone directly from Epicor
                oToAddresses.Add(oRequestingUser.Email);
            }
            oToAddresses.Add(HSUser.SPINCRAFT_ROOT_USER);

            SLDocument oSLDocument = new SLDocument();

            // create the styles we will use in this document
            SLStyle oMoney = oSLDocument.CreateStyle();
            oMoney.FormatCode = "$#,##0.00";
            SLStyle oPercentage = oSLDocument.CreateStyle();
            oPercentage.FormatCode = "0.00%";
            SLStyle oGood = oSLDocument.CreateStyle();
            oGood.ApplyNamedCellStyle(SLNamedCellStyleValues.Good);
            SLStyle oNeutral = oSLDocument.CreateStyle();
            oNeutral.ApplyNamedCellStyle(SLNamedCellStyleValues.Neutral);
            SLStyle oBad = oSLDocument.CreateStyle();
            oBad.ApplyNamedCellStyle(SLNamedCellStyleValues.Bad);

            System.Drawing.Color oRed = System.Drawing.Color.FromArgb(255, 32, 32);
            System.Drawing.Color oGreen = System.Drawing.Color.FromArgb(0, 100, 5);
            System.Drawing.Color oDRed = System.Drawing.Color.FromArgb(255, 100, 100);
            System.Drawing.Color oDGreen = System.Drawing.Color.FromArgb(50, 100, 32);
            System.Drawing.Color oDYellow = System.Drawing.Color.FromArgb(200, 200, 50);
            System.Drawing.Color oDBlue = System.Drawing.Color.FromArgb(0, 100, 200);
            System.Drawing.Color oDOrange = System.Drawing.Color.FromArgb(255, 128, 2);

            SLStyle oBelowSafetyStyle = new SLStyle();
            oBelowSafetyStyle.SetFontBold(true);
            oBelowSafetyStyle.SetFontColor(oDOrange);

            SLStyle oBelowMinimumStyle = new SLStyle();
            oBelowMinimumStyle.SetFontBold(true);
            oBelowMinimumStyle.SetFontColor(oDYellow);

            SLStyle oBelowZeroStyle = new SLStyle();
            oBelowZeroStyle.SetFontBold(true);
            oBelowZeroStyle.SetFontColor(oRed);

            SLStyle oLatePOStyle = new SLStyle();
            oLatePOStyle.SetFontBold(true);
            oLatePOStyle.SetFontColor(oRed);

            SLFill oSLFill = new SLFill();
            oSLFill.SetPatternBackgroundColor(SLThemeColorIndexValues.Dark2Color);

            SLAlignment oLeftAlignment = new SLAlignment();
            oLeftAlignment.Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left;

            SLStyle oLeftAlignmentStyle = new SLStyle();
            oLeftAlignmentStyle.Alignment = oLeftAlignment;

            SLAlignment oRightAlignment = new SLAlignment();
            oRightAlignment.Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right;

            SLStyle oRightAlignmentStyle = new SLStyle();
            oRightAlignmentStyle.Alignment = oRightAlignment;

            SLStyle oBoldStyle = new SLStyle();
            oBoldStyle.SetFontBold(true);
            oBoldStyle.SetTopBorder(BorderStyleValues.Thin, SLThemeColorIndexValues.Dark2Color);
            oBoldStyle.SetBottomBorder(BorderStyleValues.Thin, SLThemeColorIndexValues.Dark2Color);
            oBoldStyle.SetLeftBorder(BorderStyleValues.Thin, SLThemeColorIndexValues.Dark2Color);
            oBoldStyle.SetRightBorder(BorderStyleValues.Thin, SLThemeColorIndexValues.Dark2Color);
            oBoldStyle.SetFontColor(SLThemeColorIndexValues.Dark2Color);

            SLStyle oInventoryQuantityStyle = new SLStyle();
            oInventoryQuantityStyle.FormatCode = "######";
            #endregion

            #region Purchased Part Inventory Aging

            bool bDataInReport = false;
            bool bFirstWorksheet = true;
            int iNumberOfRows = 1;
            int iNumberOfColumns = 1;

            if (m_oAgeOfAllInventory.Count != 0)
            {
                if (bFirstWorksheet == true)
                {
                    oSLDocument.RenameWorksheet(SLDocument.DefaultFirstSheetName, "Aged Inventory");
                    bFirstWorksheet = false;
                }
                else
                {
                    oSLDocument.AddWorksheet("Aged Inventory");
                }
                //set column header
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "PartNum");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 50);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Type");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 10);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Serial Tracked");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Lot Tracked");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Cost Method");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Qty");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 10);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Unit Cost");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Extended Cost");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Average Age In Days");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 30);
                oSLDocument.SetCellValue(iNumberOfRows, iNumberOfColumns, "Missing Receipts");
                oSLDocument.SetColumnWidth(iNumberOfRows, iNumberOfColumns++, 20);
                iNumberOfRows++;

                foreach (HSInventoryAge oPartAge in m_oAgeOfAllInventory)
                {
                    oSLDocument.SetCellValue(iNumberOfRows, 1, oPartAge.PartNum);
                    oSLDocument.SetCellValue(iNumberOfRows, 2, oPartAge.TypeCode);
                    oSLDocument.SetCellValue(iNumberOfRows, 3, oPartAge.TrackSerialNum);
                    oSLDocument.SetCellValue(iNumberOfRows, 4, oPartAge.TrackLots);
                    oSLDocument.SetCellValue(iNumberOfRows, 5, oPartAge.CostMethod);
                    oSLDocument.SetCellValue(iNumberOfRows, 6, oPartAge.TotalOnHand);
                    oSLDocument.SetCellValue(iNumberOfRows, 7, oPartAge.Cost);
                    oSLDocument.SetCellValue(iNumberOfRows, 8, oPartAge.ExtendedCost);
                    oSLDocument.SetCellValue(iNumberOfRows, 9, oPartAge.AverageAgeInDays);
                    // just use an int for days
                    oSLDocument.SetCellStyle(iNumberOfRows, 9, oInventoryQuantityStyle);
                    oSLDocument.SetCellValue(iNumberOfRows, 10, oPartAge.MissingReceipts);
                    if (oPartAge.MissingReceipts == true)
                    {
                        oSLDocument.SetCellStyle(iNumberOfRows, 10, oBad);
                    }

                    iNumberOfRows++;
                }

                bDataInReport = true;
            }

            if (bDataInReport == true)
            {
                oSLDocument.SaveAs(sDestinationFileName);
                // Check to see if we created a file and if so email it
                if (File.Exists(sDestinationFileName) == true)
                {
                    List<string> oAttachments = new List<string>();
                    oAttachments.Add(sDestinationFileName);

                    HSEmailHelper.SendEmail(oToAddresses, "Inventory Aging Report", "Inventory Aging Report for " + sDate, oAttachments);
                }
            }
            #endregion
        }

        public void GetReceiptsForPurchasedPartsNotSerialTracked(Session oSession)
        {
            Ice.Proxy.BO.DynamicQueryImpl oDynamicQuery = WCFServiceSupport.CreateImpl<Ice.Proxy.BO.DynamicQueryImpl>(oSession, Ice.Proxy.BO.DynamicQueryImpl.UriPath);

            // we will assume that this site does a good job of stock rotation
            // so we will pull all receipt records until we can account for the
            // amount of inventory on site. This might be an iterative process
            // in that we will pull receipts starting at the todays date and
            // keep walking back in time until we have accounted for all inventory.
            DateTime dtEndDay = DateTime.Now;
            DateTime dtStartDay = dtEndDay.AddMonths(-6);
            bool bNeedMoreReceipts = true;
            // reset this list at the top of this loop as we may make multiple calls and add to this list
            m_oReceiptsInTime.Clear();
            while (bNeedMoreReceipts == true)
            {
                QueryExecutionDataSet oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_RECEIPTS_IN_TIME);
                foreach (DataRow oParameter in oQueryExecutionDataSet.ExecutionParameter)
                {
                    if (string.Compare(oParameter["ParameterID"].ToString(), "StartDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtStartDay;
                    }
                    if (string.Compare(oParameter["ParameterID"].ToString(), "EndDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtEndDay;
                    }

                }
                oQueryExecutionDataSet.AcceptChanges();
                DataSet oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_RECEIPTS_IN_TIME, oQueryExecutionDataSet);
                // its possible we never got a receipt for this part so we should check for no returned data and use this to mean the receipt does not exist
                if (oDataSet.Tables[0].Rows.Count == 0)
                {
                    // we have no more receipts to check
                    bNeedMoreReceipts = false;
                    break;
                }
                foreach (DataRow oRow in oDataSet.Tables[0].Rows)
                {
                    m_oReceiptsInTime.Add(new HSReceiptInTime(oRow));
                }

                // now we can evaluate to see if we have enough received in to cover the parts on hand
                bNeedMoreReceipts = false;
                foreach (HSInventoryAge oPartAge in m_oPurchasedPartsNotSerialTracked)
                {
                    decimal dQtyOnHand = oPartAge.TotalOnHand;
                    decimal dTotalReceived = 0M;
                    // get all receipts for this part
                    List<HSReceiptInTime> oReceiptsForPart = m_oReceiptsInTime.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0) && (string.Compare(oItem.LotNum, oPartAge.LotNum, true) == 0)).ToList();
                    if (oReceiptsForPart.Count > 0)
                    {
                        dTotalReceived = oReceiptsForPart.Sum(x => x.OurQty);
                    }

                    // if we do not have enough parts on hand then we need to query more data
                    if (dTotalReceived < dQtyOnHand)
                    {
                        bNeedMoreReceipts = true;
                        // set the end date to one day before our last start date
                        dtEndDay = dtStartDay.AddDays(-1);
                        // move the start date to 6 months before the new end date
                        dtStartDay = dtEndDay.AddMonths(-6);
                        break;
                    }
                }
            }
        }

        public void GetReceiptsForPurchasedPartsLotTracked(Session oSession)
        {
            Ice.Proxy.BO.DynamicQueryImpl oDynamicQuery = WCFServiceSupport.CreateImpl<Ice.Proxy.BO.DynamicQueryImpl>(oSession, Ice.Proxy.BO.DynamicQueryImpl.UriPath);

            // we will assume that this site does a good job of stock rotation
            // so we will pull all receipt records until we can account for the
            // amount of inventory on site. This might be an iterative process
            // in that we will pull receipts starting at the todays date and
            // keep walking back in time until we have accounted for all inventory.
            DateTime dtEndDay = DateTime.Now;
            DateTime dtStartDay = dtEndDay.AddMonths(-6);
            bool bNeedMoreReceipts = true;
            // reset this list at the top of this loop as we may make multiple calls and add to this list
            m_oReceiptsInTime.Clear();
            while (bNeedMoreReceipts == true)
            {
                QueryExecutionDataSet oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_RECEIPTS_IN_TIME);
                foreach (DataRow oParameter in oQueryExecutionDataSet.ExecutionParameter)
                {
                    if (string.Compare(oParameter["ParameterID"].ToString(), "StartDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtStartDay;
                    }
                    if (string.Compare(oParameter["ParameterID"].ToString(), "EndDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtEndDay;
                    }

                }
                oQueryExecutionDataSet.AcceptChanges();
                DataSet oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_RECEIPTS_IN_TIME, oQueryExecutionDataSet);
                // its possible we never got a receipt for this part so we should check for no returned data and use this to mean the receipt does not exist
                if (oDataSet.Tables[0].Rows.Count == 0)
                {
                    // we have no more receipts to check
                    bNeedMoreReceipts = false;
                    break;
                }
                foreach (DataRow oRow in oDataSet.Tables[0].Rows)
                {
                    m_oReceiptsInTime.Add(new HSReceiptInTime(oRow));
                }

                // now we can evaluate to see if we have enough received in to cover the parts on hand
                bNeedMoreReceipts = false;
                foreach (HSInventoryAge oPartAge in m_oPurchasedPartsNotSerialTracked)
                {
                    decimal dQtyOnHand = oPartAge.TotalOnHand;
                    decimal dTotalReceived = 0M;
                    // get all receipts for this part -- must match by part number and lot number
                    List<HSReceiptInTime> oReceiptsForPart = m_oReceiptsInTime.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0) && (string.Compare(oItem.LotNum, oPartAge.LotNum, true) ==0)).ToList();
                    if (oReceiptsForPart.Count > 0)
                    {
                        dTotalReceived = oReceiptsForPart.Sum(x => x.OurQty);
                    }

                    // if we do not have enough parts on hand then we need to query more data
                    if (dTotalReceived < dQtyOnHand)
                    {
                        bNeedMoreReceipts = true;
                        // set the end date to one day before our last start date
                        dtEndDay = dtStartDay.AddDays(-1);
                        // move the start date to 6 months before the new end date
                        dtStartDay = dtEndDay.AddMonths(-6);
                        break;
                    }
                }
            }
        }

        public void GetManufactureToStockTransactionsForManufacturedPartsNotSerialTracked(Session oSession)
        {
            Ice.Proxy.BO.DynamicQueryImpl oDynamicQuery = WCFServiceSupport.CreateImpl<Ice.Proxy.BO.DynamicQueryImpl>(oSession, Ice.Proxy.BO.DynamicQueryImpl.UriPath);

            // we will assume that this site does a good job of stock rotation
            // so we will pull all manufacture to stock records until we can account for the
            // amount of inventory on site. This might be an iterative process
            // in that we will pull transactions starting at todays date and
            // keep walking back in time until we have accounted for all inventory.
            DateTime dtEndDay = DateTime.Now;
            DateTime dtStartDay = dtEndDay.AddMonths(-6);
            bool bNeedMoreTransactions = true;
            // reset this list at the top of this loop as we may make multiple calls and add to this list
            m_oManufactureToStockTransactionsInTime.Clear();
            while (bNeedMoreTransactions == true)
            {
                QueryExecutionDataSet oQueryExecutionDataSet = oDynamicQuery.GetQueryExecutionParametersByID(BAQConstants.QUERY_GET_MFG_STK_TRANS_IN_DATE_RANGE);
                foreach (DataRow oParameter in oQueryExecutionDataSet.ExecutionParameter)
                {
                    if (string.Compare(oParameter["ParameterID"].ToString(), "StartDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtStartDay;
                    }
                    if (string.Compare(oParameter["ParameterID"].ToString(), "EndDate") == 0)
                    {
                        oParameter["ParameterValue"] = dtEndDay;
                    }

                }
                oQueryExecutionDataSet.AcceptChanges();
                DataSet oDataSet = oDynamicQuery.ExecuteByID(BAQConstants.QUERY_GET_MFG_STK_TRANS_IN_DATE_RANGE, oQueryExecutionDataSet);
                // its possible we never got a receipt for this part so we should check for no returned data and use this to mean the receipt does not exist
                if (oDataSet.Tables[0].Rows.Count == 0)
                {
                    // we have no more receipts to check
                    bNeedMoreTransactions = false;
                    break;
                }
                foreach (DataRow oRow in oDataSet.Tables[0].Rows)
                {
                    m_oManufactureToStockTransactionsInTime.Add(new HSMfgToStockTransaction(oRow));
                }

                // now we can evaluate to see if we have enough received in to cover the parts on hand
                bNeedMoreTransactions = false;
                foreach (HSInventoryAge oPartAge in m_oManufacturedPartsNotSerialTracked)
                {
                    decimal dQtyOnHand = oPartAge.TotalOnHand;
                    decimal dTotalReceived = 0M;
                    // get all MFG-STK for this part -- must match by part number
                    List<HSMfgToStockTransaction> oMfgToStkTransactionsForPart = m_oManufactureToStockTransactionsInTime.Where(oItem => (string.Compare(oItem.PartNum, oPartAge.PartNum, true) == 0)).ToList();
                    if (oMfgToStkTransactionsForPart.Count > 0)
                    {
                        dTotalReceived = oMfgToStkTransactionsForPart.Sum(x => x.TranQty);
                    }

                    // if we do not have enough parts on hand then we need to query more data
                    if (dTotalReceived < dQtyOnHand)
                    {
                        bNeedMoreTransactions = true;
                        // set the end date to one day before our last start date
                        dtEndDay = dtStartDay.AddDays(-1);
                        // move the start date to 6 months before the new end date
                        dtStartDay = dtEndDay.AddMonths(-6);
                        break;
                    }
                }
            }
        }

        #endregion

        #region Data Members
        private List<HSReceiptInTime> m_oReceiptsInTime = new List<HSReceiptInTime>();
        private List<HSSerialNumbersInInventory> m_oAllSerialNumbers = new List<HSSerialNumbersInInventory>();
        private List<HSMfgToStockTransaction> m_oManufactureToStockTransactionsInTime = new List<HSMfgToStockTransaction>();

        private List<HSInventoryAge> m_oAgeOfAllInventory = new List<HSInventoryAge>();
        private List<HSInventoryAge> m_oPurchasedPartsNotSerialTracked = new List<HSInventoryAge>();
        private List<HSInventoryAge> m_oPurchasedPartsSerialTracked = new List<HSInventoryAge>();

        private List<HSInventoryAge> m_oManufacturedPartsNotSerialTracked = new List<HSInventoryAge>();
        private List<HSInventoryAge> m_oManufacturedPartsSerialTracked = new List<HSInventoryAge>();
        #endregion
    }

    public class HSInventoryAge
    {
        #region Constructors
        public HSInventoryAge(DataRow oDataRow)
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
            if (oDataRow["Part_TrackLots"] != DBNull.Value)
            {
                m_bTrackLots = (bool)oDataRow["Part_TrackLots"];
            }
            if (oDataRow["Part_TrackSerialNum"] != DBNull.Value)
            {
                m_bTrackSerialNum = (bool)oDataRow["Part_TrackSerialNum"];
            }
            if (oDataRow["PartBin_LotNum"] != DBNull.Value)
            {
                m_sLotNum = (string)oDataRow["PartBin_LotNum"];
            }
            if (oDataRow["PartLot_FirstRefDate"] != DBNull.Value)
            {
                m_dtFirstRefDate = (DateTime)oDataRow["PartLot_FirstRefDate"];
            }
            if (oDataRow["Part_CostMethod"] != DBNull.Value)
            {
                m_sCostMethod = (string)oDataRow["Part_CostMethod"];
            }
            if (oDataRow["Calculated_Cost"] != DBNull.Value)
            {
                m_dCost = (decimal)oDataRow["Calculated_Cost"];
            }
            if (oDataRow["Calculated_TotalOnHand"] != DBNull.Value)
            {
                m_dTotalOnHand = (decimal)oDataRow["Calculated_TotalOnHand"];
            }
            m_dExtendedCost = m_dCost * m_dTotalOnHand;
        }
        #endregion

        #region Methods
        public void CalculateAverageAgeForNonSerialTrackedPurchasePartInventory(List<HSReceiptInTime> oReceiptsForPart)
        {
            // because these are purchased parts that are not serial tracked, we will
            // look for receipts that cover the quantity on hand.
            // the list of receipts passed in matches this part number and the lot number
            if ((oReceiptsForPart == null) || (oReceiptsForPart.Count == 0))
            {
                m_bMissingReceipts = true;
                m_dAverageNumberOfDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;
            }
            else
            {
                decimal dLastAgeInDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;

                // we will ensure the order of these receipts is from newest to oldest
                oReceiptsForPart = oReceiptsForPart.OrderByDescending(oItem => oItem.ReceiptDate).ToList();
                decimal dRemainingQty = m_dTotalOnHand;
                decimal dQtyReceived = 0M;
                decimal dAverageAgeInDays = 0M;
                foreach (HSReceiptInTime oReceipt in oReceiptsForPart)
                {
                    // decrement the amount received from the remaining qty
                    if (oReceipt.OurQty > dRemainingQty)
                    {
                        // we only decrement the amount needed to get to zero
                        dQtyReceived = dRemainingQty;
                    }
                    else
                    {
                        dQtyReceived = oReceipt.OurQty;
                    }

                    // recompute the average age in days for this part based on how many we have already received in and how many we are receiving in on this receipt

                    // first step is to get the age of the items from this receipt in days
                    TimeSpan oDelta = DateTime.Now - oReceipt.ReceiptDate;
                    int iNumberOfDays = oDelta.Days;
                    // hang onto this in case we need it for items never received
                    dLastAgeInDays = iNumberOfDays;

                    // determine the number of items we have received before this receipt
                    decimal dTotalReceivedBeforeThisReceipt = m_dTotalOnHand - dRemainingQty;
                    // determine the total number of days by multiplying the qty by the current running average
                    decimal dTotalDays = dAverageAgeInDays * dTotalReceivedBeforeThisReceipt;
                    // now update the total
                    dTotalDays += (iNumberOfDays * dQtyReceived);
                    decimal dTotalReceivedWithThisReceipt = dTotalReceivedBeforeThisReceipt + dQtyReceived;
                    if (dTotalReceivedWithThisReceipt != 0)
                    {
                        dAverageAgeInDays = dTotalDays / dTotalReceivedWithThisReceipt;
                    }
                    else
                    {
                        // shouldn't get here but if we do then we do not affect the average age in days
                    }

                    // decrement the amount received in
                    dRemainingQty = dRemainingQty - dQtyReceived;

                    // check to see if we have received in enough to get out of this loop
                    if (dRemainingQty <= 0)
                    {
                        // get out of this loop
                        break;
                    }
                }

                if (dRemainingQty > 0)
                {
                    // didnt read in enough receipts so we add in the remaining parts at the max date

                    // we will set the qty recevied to whatever is left
                    dQtyReceived = dRemainingQty;

                    // determine the number of items we have received before this receipt
                    decimal dTotalReceivedBeforeThisReceipt = m_dTotalOnHand - dRemainingQty;
                    // determine the total number of days by multiplying the qty by the current running average
                    decimal dTotalDays = dAverageAgeInDays * dTotalReceivedBeforeThisReceipt;
                    // now update the total - we use the last receipts age in days since we have no better answer
                    dTotalDays += (dLastAgeInDays * dQtyReceived);
                    decimal dTotalReceivedWithThisReceipt = dTotalReceivedBeforeThisReceipt + dQtyReceived;
                    if (dTotalReceivedWithThisReceipt != 0)
                    {
                        dAverageAgeInDays = dTotalDays / dTotalReceivedWithThisReceipt;
                    }
                    else
                    {
                       // shouldn't get here but if we do then we do not affect the average age in days
                    }

                    // decrement the amount received in
                    dRemainingQty = dRemainingQty - dQtyReceived;

                    // set the flag indicating we did not get all receipts
                    m_bMissingReceipts = true;
                }
                else
                {
                    // now set our average age in days for this inventory
                    m_dAverageNumberOfDays = dAverageAgeInDays;
                }
            }
        }

        public void CalculateAverageAgeForSerialTrackedInventory(List<HSSerialNumbersInInventory> oSerialNumbersForPartNumber)
        {
            // because these are parts that are serial tracked, we will
            // look for serial numbers that cover the quantity on hand.
            // the list of serial numbers passed in matches this part number
            if ((oSerialNumbersForPartNumber == null) || (oSerialNumbersForPartNumber.Count == 0))
            {
                m_bMissingReceipts = true;
                m_dAverageNumberOfDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;
            }
            else
            {
                decimal dLastAgeInDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;

                // we will ensure the order of these serial numbers is from most recent to oldest
                oSerialNumbersForPartNumber = oSerialNumbersForPartNumber.OrderByDescending(oItem => oItem.CreateDate).ToList();
                // we will walk through the list of serial numbers

                int iTotalNumberOfDays = 0;
                decimal dRemainingQty = m_dTotalOnHand;
                foreach (HSSerialNumbersInInventory oSerialNumber in oSerialNumbersForPartNumber)
                {
                    // first step is to get the age of this serial number in days
                    TimeSpan oDelta = DateTime.Now - oSerialNumber.CreateDate;
                    // hang onto the number of days in case we do not have enough serial numbers
                    dLastAgeInDays = oDelta.Days;
                    iTotalNumberOfDays += oDelta.Days;

                    // since serial numbers are tracked per each we decrement the remaining qty by 1
                    dRemainingQty = dRemainingQty - 1.0M;

                    // check to see if we have received in enough to get out of this loop
                    if (dRemainingQty <= 0)
                    {
                        // get out of this loop
                        break;
                    }
                }

                if (dRemainingQty > 0)
                {
                    // didnt read in enough serial numbers so we add in the missing serial numbers usign the max date
                    iTotalNumberOfDays += (int)(dRemainingQty * dLastAgeInDays);

                    // set the flag indicating we did not get all receipts
                    m_bMissingReceipts = true;
                }
          
                // now we can compute our average age in days for this inventory
                m_dAverageNumberOfDays = iTotalNumberOfDays / m_dTotalOnHand;
                
            }
        }

        public void CalculateAverageAgeForNonSerialTrackedManufacturedPartInventory(List<HSMfgToStockTransaction> oTransactionsForPart)
        {
            // because these are manufactured parts that are not serial tracked, we will
            // look for specific transactions (MFG-STK) that cover the quantity on hand.
            // the list of transactions passed in matches this part number
            if ((oTransactionsForPart == null) || (oTransactionsForPart.Count == 0))
            {
                m_bMissingReceipts = true;
                m_dAverageNumberOfDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;
            }
            else
            {
                decimal dLastAgeInDays = DEFAULT_AVERAGE_NUMBER_OF_DAYS;

                // we will ensure the order of these transactions is from newest to oldest
                oTransactionsForPart = oTransactionsForPart.OrderByDescending(oItem => oItem.TranDate).ToList();
                decimal dRemainingQty = m_dTotalOnHand;
                decimal dQtyReceived = 0M;
                decimal dAverageAgeInDays = 0M;
                foreach (HSMfgToStockTransaction oTransaction in oTransactionsForPart)
                {
                    // decrement the amount received from the remaining qty
                    if (oTransaction.TranQty > dRemainingQty)
                    {
                        // we only decrement the amount needed to get to zero
                        dQtyReceived = dRemainingQty;
                    }
                    else
                    {
                        dQtyReceived = oTransaction.TranQty;
                    }

                    // recompute the average age in days for this part based on how many we have already received in and how many we are receiving in on this transaction

                    // first step is to get the age of the items from this transaction in days
                    TimeSpan oDelta = DateTime.Now - oTransaction.TranDate;
                    int iNumberOfDays = oDelta.Days;
                    // hang onto this in case we need it for items never received
                    dLastAgeInDays = iNumberOfDays;

                    // determine the number of items we have received before this transaction
                    decimal dTotalReceivedBeforeThisTransaction = m_dTotalOnHand - dRemainingQty;
                    // determine the total number of days by multiplying the qty by the current running average
                    decimal dTotalDays = dAverageAgeInDays * dTotalReceivedBeforeThisTransaction;
                    // now update the total
                    dTotalDays += (iNumberOfDays * dQtyReceived);
                    decimal dTotalReceivedWithThisTransaction = dTotalReceivedBeforeThisTransaction + dQtyReceived;
                    if (dTotalReceivedWithThisTransaction != 0)
                    {
                        dAverageAgeInDays = dTotalDays / dTotalReceivedWithThisTransaction;
                    }
                    else
                    {
                        // shouldn't get here but if we do then we do not affect the average age in days
                    }

                    // decrement the amount received in
                    dRemainingQty = dRemainingQty - dQtyReceived;

                    // check to see if we have received in enough to get out of this loop
                    if (dRemainingQty <= 0)
                    {
                        // get out of this loop
                        break;
                    }
                }

                if (dRemainingQty > 0)
                {
                    // didnt read in enough transactions so we add in the remaining parts at the max date

                    // we will set the qty recevied to whatever is left
                    dQtyReceived = dRemainingQty;

                    // determine the number of items we have received before this transaction
                    decimal dTotalReceivedBeforeThisReceipt = m_dTotalOnHand - dRemainingQty;
                    // determine the total number of days by multiplying the qty by the current running average
                    decimal dTotalDays = dAverageAgeInDays * dTotalReceivedBeforeThisReceipt;
                    // now update the total - we use the last receipts age in days since we have no better answer
                    dTotalDays += (dLastAgeInDays * dQtyReceived);
                    decimal dTotalReceivedWithThisReceipt = dTotalReceivedBeforeThisReceipt + dQtyReceived;
                    if (dTotalReceivedWithThisReceipt != 0)
                    {
                        dAverageAgeInDays = dTotalDays / dTotalReceivedWithThisReceipt;
                    }
                    else
                    {
                        // shouldn't get here but if we do then we do not affect the average age in days
                    }

                    // decrement the amount received in
                    dRemainingQty = dRemainingQty - dQtyReceived;

                    // set the flag indicating we did not get all receipts
                    m_bMissingReceipts = true;
                }
                else
                {
                    // now set our average age in days for this inventory
                    m_dAverageNumberOfDays = dAverageAgeInDays;
                }
            }
        }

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

        public bool TrackLots
        {
            get { return m_bTrackLots; }
        }
        public bool TrackSerialNum
        {
            get { return m_bTrackSerialNum; }
        }
        public string LotNum
        {
            get { return m_sLotNum; }
        }

        public DateTime FirstRefDate
        {
            get { return m_dtFirstRefDate; }
        }
        public string CostMethod
        {
            get { return m_sCostMethod; }
        }
        public decimal Cost
        {
            get { return m_dCost; }
        }
        public decimal TotalOnHand
        {
            get { return m_dTotalOnHand; }
        }

        public decimal AverageAgeInDays
        {
            get { return m_dAverageNumberOfDays; }
        }

        public bool MissingReceipts
        {
            get { return m_bMissingReceipts; }
        }
        public decimal ExtendedCost
        {
            get { return m_dExtendedCost; }
        }
        #endregion

        #region Data Members
        private string m_sCompany;
        private string m_sPartNum;
        private string m_sTypeCode;
        private bool m_bTrackLots;
        private bool m_bTrackSerialNum;
        private string m_sLotNum;
        private DateTime m_dtFirstRefDate;
        private string m_sCostMethod;
        private decimal m_dCost;
        private decimal m_dTotalOnHand;

        private bool m_bMissingReceipts;
        private decimal m_dAverageNumberOfDays;
        private decimal m_dExtendedCost;

        private const decimal DEFAULT_AVERAGE_NUMBER_OF_DAYS = 365 * 10;
        #endregion
    }
}
