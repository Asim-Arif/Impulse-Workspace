using Dapper;
using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Accounts;
using DataAccessLibrary.Models.ViewModels.Stock;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Stock
{
    public class VendorBillingDataAccess : IVendorBillingDataAccess
    {
        private readonly string _connectionString;
        private readonly ILogger<VendorBillingDataAccess> _logger;
        private readonly IVouchersDataAccess _vouchersDataAccess;

        public VendorBillingDataAccess(
            IConfiguration configuration,
            ILogger<VendorBillingDataAccess> logger,
            IVouchersDataAccess vouchersDataAccess)
        {
            _connectionString = configuration.GetConnectionString("DefaultConnection")
                             ?? throw new InvalidOperationException("Connection string 'DefaultConnection' not found.");
            _logger = logger;
            _vouchersDataAccess = vouchersDataAccess;
        }

        public async Task<IEnumerable<VendorLookupModel>> GetVendorsAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            return await db.QueryAsync<VendorLookupModel>(
                "SELECT AccNo, AccTitle FROM VVenders WHERE Active = 1 ORDER BY AccTitle");
        }

        public async Task<IEnumerable<AccountLookupModel>> GetActiveAccountsAsync()
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            return await db.QueryAsync<AccountLookupModel>(
                "SELECT AccNo, AccTitle FROM VActiveAccounts ORDER BY AccTitle");
        }

        public async Task<IEnumerable<VendorBillingRowViewModel>> GetUnpostedReceivingsAsync(
            string vendorAccNo, DateTime dateFrom, DateTime dateTo, int catalogType = 0)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var hasCatalogCol = await db.ExecuteScalarAsync<int?>(
                "SELECT COL_LENGTH('dbo.VendRcvd', 'Item_Catalog_Type')");
            string catFilter = hasCatalogCol.HasValue
                ? " AND RcvID IN (SELECT RcvID FROM dbo.VendRcvd WHERE ISNULL(Item_Catalog_Type, 0) = @CatalogType)"
                : string.Empty;
            var sql = $@"
                SELECT EntryID, PORefNo, RcvDate, MaterialID, RMName,
                       QtyRcvd, ExtraQtyRcvd, QtyRejected, Rate, IssuanceType
                FROM VVendRcvdDetailPO
                WHERE RcvDate BETWEEN @DateFrom AND @DateTo
                  AND VendID = @VendorAccNo
                  AND SampleOrder = 0
                  AND EntryID NOT IN (SELECT VRDPO_RefID FROM VenderPostedBillsDetail)
                  AND EntryID NOT IN (SELECT VRDPO_RefID FROM VendRcvdDetailPO_Hidden_Billing)
                  {catFilter}
                ORDER BY RcvDate, EntryID";
            return await db.QueryAsync<VendorBillingRowViewModel>(sql,
                new
                {
                    DateFrom = dateFrom.Date,
                    DateTo = dateTo.Date.AddDays(1).AddSeconds(-1),
                    VendorAccNo = vendorAccNo,
                    CatalogType = catalogType
                });
        }

        public async Task<IEnumerable<MaterialDeductionRowViewModel>> GetMaterialIssuancesAsync(string vendorAccNo, int catalogType = 0)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var hasCatalogCol = await db.ExecuteScalarAsync<int?>(
                "SELECT COL_LENGTH('dbo.RawMaterialIssuance', 'Item_Catalog_Type')");
            string catFilter = hasCatalogCol.HasValue
                ? " AND IssNo IN (SELECT IssNo FROM dbo.RawMaterialIssuance WHERE ISNULL(Item_Catalog_Type, 0) = @CatalogType)"
                : string.Empty;
            var sql = $@"
                SELECT EntryID, IssNo, DT, RMID1, RMName, Price, Qty
                FROM VRawMaterialIssuance
                WHERE AccNo = @AccNo AND VchrNo IS NULL
                  {catFilter}
                ORDER BY DT";
            return await db.QueryAsync<MaterialDeductionRowViewModel>(sql, new { AccNo = vendorAccNo, CatalogType = catalogType });
        }

        public async Task<decimal> GetShortTermDeductionAsync(string vendorAccNo)
        {
            if (string.IsNullOrWhiteSpace(vendorAccNo)) return 0m;

            using IDbConnection db = new SqlConnection(_connectionString);
            const string sql = @"
                SELECT
                    ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerAdvancesShort WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerPostedBills_STDeductions WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(vsd.Amount, 0))
                              FROM VenderPostedBills_STDeductions vsd
                              INNER JOIN VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
                              WHERE vpb.AccNo = @AccNo), 0)";
            decimal balance = await db.ExecuteScalarAsync<decimal>(sql, new { AccNo = vendorAccNo });
            return balance > 0 ? balance : 0m;
        }

        public async Task<decimal> GetLongTermDeductionAsync(string vendorAccNo)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var result = await db.QueryFirstOrDefaultAsync<dynamic>(
                "SELECT ActualDeductionAmount FROM VMakerAdvancesDeduction WHERE AccNo = @AccNo",
                new { AccNo = vendorAccNo });
            return result == null ? 0 : (decimal)(result.ActualDeductionAmount ?? 0);
        }

        public async Task<int> GetNextBillNoAsync(string vendorAccNo)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var max = await db.ExecuteScalarAsync<int?>(
                "SELECT MAX(BillNo) FROM VenderPostedBills WHERE AccNo = @AccNo",
                new { AccNo = vendorAccNo });
            return (max ?? 0) + 1;
        }

        public async Task UpdateReceivingRateAsync(int entryId, float newRate)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            await db.ExecuteAsync(
                "UPDATE VendRcvdDetailPO SET Rate = @Rate WHERE EntryID = @EntryID",
                new { Rate = newRate, EntryID = entryId });
        }

        public async Task HideFromBillingAsync(int entryId, string userName, string machineName)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            await db.ExecuteAsync(
                @"INSERT INTO VendRcvdDetailPO_Hidden_Billing (VRDPO_RefID, UserName, MachineName)
                  VALUES (@EntryID, @UserName, @MachineName)",
                new { EntryID = entryId, UserName = userName, MachineName = machineName });
        }

        public async Task<List<int>> GetPendingBillingEntryIdsAsync(DateTime dateFrom, DateTime dateTo, int catalogType = 0)
        {
            using IDbConnection db = new SqlConnection(_connectionString);
            var hasCatalogCol = await db.ExecuteScalarAsync<int?>(
                "SELECT COL_LENGTH('dbo.VendRcvd', 'Item_Catalog_Type')");
            string catFilter = hasCatalogCol.HasValue
                ? " AND RcvID IN (SELECT RcvID FROM dbo.VendRcvd WHERE ISNULL(Item_Catalog_Type, 0) = @CatalogType)"
                : string.Empty;
            string sql = $@"
                SELECT EntryID
                FROM VVendRcvdDetailPO
                WHERE RcvDate BETWEEN @DateFrom AND @DateTo
                  AND EntryID NOT IN (SELECT VRDPO_RefID FROM VenderPostedBillsDetail)
                  {catFilter}
                ORDER BY AccTitle, RcvDate";

            var ids = await db.QueryAsync<int>(sql, new
            {
                DateFrom = dateFrom.Date,
                DateTo = dateTo.Date.AddDays(1).AddSeconds(-1),
                CatalogType = catalogType
            });
            return ids.ToList();
        }

        public async Task<(int BillNo, string VchrNo)> SavePostedBillAsync(VendorBillingPostModel model)
        {
            if (model.CheckedEntryIDs == null || !model.CheckedEntryIDs.Any())
                throw new InvalidOperationException("No receiving entries selected to post.");

            decimal roundedAmountToPost = Math.Round(model.AmountToPost, 0, MidpointRounding.AwayFromZero);
            if (roundedAmountToPost <= 0)
                throw new InvalidOperationException($"Invalid Amount to Post ({roundedAmountToPost:N0}). Must be greater than zero.");

            int manualDedInt = Convert.ToInt32(Math.Round(model.ManualDedAmt, 0, MidpointRounding.AwayFromZero));
            int stDedInt = Convert.ToInt32(Math.Round(model.STDeduction, 0, MidpointRounding.AwayFromZero));
            int ltDedInt = Convert.ToInt32(Math.Round(model.LTDeduction, 0, MidpointRounding.AwayFromZero));
            int materialDedInt = Convert.ToInt32(Math.Round(model.MaterialDedAmt, 0, MidpointRounding.AwayFromZero));

            using IDbConnection db = new SqlConnection(_connectionString);
            db.Open();
            using var transaction = db.BeginTransaction();
            try
            {
                // 0a. Duplicate VRDPO_RefID guard under UPDLOCK, HOLDLOCK
                var alreadyBilled = (await db.QueryAsync<int>(@"
                    SELECT VRDPO_RefID
                    FROM VenderPostedBillsDetail WITH (UPDLOCK, HOLDLOCK)
                    WHERE VRDPO_RefID IN @EntryIDs",
                    new { EntryIDs = model.CheckedEntryIDs }, transaction)).ToList();

                if (alreadyBilled.Any())
                {
                    throw new InvalidOperationException(
                        $"One or more selected receiving entries have already been billed (EntryIDs: {string.Join(", ", alreadyBilled)}). Please refresh.");
                }

                // 0b. Generate sequential BillNo under UPDLOCK, HOLDLOCK
                int billNo = await db.ExecuteScalarAsync<int>(@"
                    SELECT ISNULL(MAX(BillNo), 0) + 1
                    FROM VenderPostedBills WITH (UPDLOCK, HOLDLOCK)
                    WHERE BillNo IS NOT NULL AND AccNo = @AccNo",
                    new { AccNo = model.VendorAccNo }, transaction);

                // 0c. Post Journal Voucher inside the SAME atomic transaction
                string description = $"Computer Bill No. {model.VendorAccTitle} / {billNo} - {model.PostingDate.Year}";
                long nextSNo = await _vouchersDataAccess.GetNextSNo(model.PostingDate, "Vouchers", db, transaction);

                var voucher = new VoucherViewModel
                {
                    VchrNo = "JV-000", // InsertVoucherHead_SP extracts "JV" and generates sequential JV-yyMMdd-NNN under UPDLOCK
                    DT = model.PostingDate,
                    UserName = model.UserName,
                    MachineName = model.MachineName,
                    Notes = description,
                    JVType = 0,
                    PostedThroughJVForm = false,
                    LineItems = new List<VoucherLineItemViewModel>
                    {
                        new VoucherLineItemViewModel
                        {
                            SNo = nextSNo,
                            VDate = model.PostingDate,
                            AccNo = model.DebitHeadAccNo,
                            AccTitle = model.DebitHeadAccTitle ?? string.Empty,
                            Description = description,
                            Debit = roundedAmountToPost,
                            Credit = 0,
                            Balance = 0,
                            CSNo = 0
                        },
                        new VoucherLineItemViewModel
                        {
                            SNo = nextSNo + 1,
                            VDate = model.PostingDate,
                            AccNo = model.VendorAccNo,
                            AccTitle = model.VendorAccTitle ?? string.Empty,
                            Description = description,
                            Debit = 0,
                            Credit = roundedAmountToPost,
                            Balance = 0,
                            CSNo = 0
                        }
                    }
                };

                string vchrNo = await _vouchersDataAccess.ExecuteVoucherSave(voucher, db, transaction);

                // 1. Insert header into VenderPostedBills
                var hasBillCatalogCol = await db.ExecuteScalarAsync<int?>(
                    "SELECT COL_LENGTH('dbo.VenderPostedBills', 'Item_Catalog_Type')", transaction: transaction);

                var insertBillSql = hasBillCatalogCol.HasValue
                    ? @"
                        INSERT INTO VenderPostedBills
                            (AccNo, DT, UserName, MachineName, BillNo, ManualDedAmt, STDeduction, LTDeduction,
                             MaterialDedAmt, VchrNo, DTFrom, DTTo, SampleBilling, Item_Catalog_Type)
                        VALUES
                            (@AccNo, @DT, @UserName, @MachineName, @BillNo, @ManualDedAmt, @STDeduction, @LTDeduction,
                             @MaterialDedAmt, @VchrNo, @DTFrom, @DTTo, 0, @ItemCatalogType);
                        SELECT CAST(SCOPE_IDENTITY() AS INT);"
                    : @"
                        INSERT INTO VenderPostedBills
                            (AccNo, DT, UserName, MachineName, BillNo, ManualDedAmt, STDeduction, LTDeduction,
                             MaterialDedAmt, VchrNo, DTFrom, DTTo, SampleBilling)
                        VALUES
                            (@AccNo, @DT, @UserName, @MachineName, @BillNo, @ManualDedAmt, @STDeduction, @LTDeduction,
                             @MaterialDedAmt, @VchrNo, @DTFrom, @DTTo, 0);
                        SELECT CAST(SCOPE_IDENTITY() AS INT);";

                var billEntryId = await db.ExecuteScalarAsync<int>(insertBillSql, new
                {
                    AccNo = model.VendorAccNo,
                    DT = DateTime.Today,
                    model.UserName,
                    model.MachineName,
                    BillNo = billNo,
                    ManualDedAmt = manualDedInt,
                    STDeduction = stDedInt,
                    LTDeduction = ltDedInt,
                    MaterialDedAmt = materialDedInt,
                    model.ItemCatalogType,
                    VchrNo = vchrNo,
                    DTFrom = model.DateFrom,
                    DTTo = model.DateTo
                }, transaction);

                // 2. Insert checked order receiving entries
                foreach (var id in model.CheckedEntryIDs)
                {
                    await db.ExecuteAsync(
                        "INSERT INTO VenderPostedBillsDetail (RefID, VRDPO_RefID) VALUES (@RefID, @VRDPO_RefID)",
                        new { RefID = billEntryId, VRDPO_RefID = id }, transaction);
                }

                // 3. Insert material issuance detail links
                foreach (var id in model.MaterialIssuanceEntryIDs)
                {
                    await db.ExecuteAsync(
                        "INSERT INTO VenderPostedBillsIssuanceDetails (RefID, VRMID_RefID) VALUES (@RefID, @VRMID_RefID)",
                        new { RefID = billEntryId, VRMID_RefID = id }, transaction);
                }

                // 4. Insert manual deductions
                foreach (var ded in model.ManualDeductions)
                {
                    await db.ExecuteAsync(
                        "INSERT INTO VenderPostedBills_ManualDeductions (Description, Amount, VPB_RefID) VALUES (@Desc, @Amount, @RefID)",
                        new { Desc = ded.Description, Amount = Convert.ToInt32(Math.Round(ded.Amount, 0, MidpointRounding.AwayFromZero)), RefID = billEntryId }, transaction);
                }

                // 5. If Long Term Deduction > 0, record maker amount cleared
                if (ltDedInt > 0)
                {
                    await db.ExecuteAsync(
                        "INSERT INTO MakerAmtCleared (AccNo, DT, AmtClrd, VchrNo) VALUES (@AccNo, @DT, @Amt, @VchrNo)",
                        new { AccNo = model.VendorAccNo, DT = model.PostingDate, Amt = ltDedInt, VchrNo = vchrNo },
                        transaction);
                }

                // 6. If Short Term Deduction > 0, record it
                if (stDedInt > 0)
                {
                    await db.ExecuteAsync(
                        "INSERT INTO VenderPostedBills_STDeductions (VPB_RefID, Amount) VALUES (@RefID, @Amount)",
                        new { RefID = billEntryId, Amount = stDedInt }, transaction);
                }

                transaction.Commit();
                return (billNo, vchrNo);
            }
            catch
            {
                transaction.Rollback();
                throw;
            }
        }
    }
}
