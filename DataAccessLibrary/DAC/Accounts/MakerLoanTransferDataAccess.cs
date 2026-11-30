using Dapper;
using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Microsoft.Data.SqlClient;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Accounts
{
    public class MakerLoanTransferDataAccess : IMakerLoanTransferDataAccess
    {
        private readonly IConfiguration _config;

        public MakerLoanTransferDataAccess(IConfiguration config)
        {
            _config = config;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection");

        public async Task<List<MakerAccountModel>> GetMakerAccountsAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT VendID, AccNo, ISNULL(MakerNo, '') AS MakerNo, AccTitle AS MakerName, AccTitle
                           FROM VVendersAndMakers 
                           WHERE AccNo IS NOT NULL AND AccNo <> '' 
                           ORDER BY AccNo";

            var list = (await db.QueryAsync<MakerAccountModel>(sql)).ToList();
            return list;
        }

        public async Task<MakerLoanBalanceModel> GetMakerBalancesAsync(string accNo)
        {
            var model = new MakerLoanBalanceModel { AccNo = accNo };
            if (string.IsNullOrWhiteSpace(accNo)) return model;

            using IDbConnection db = new SqlConnection(ConnectionString);

            string ltSql = @"SELECT TotalAmountTaken, TotalAmountCleared, ActualDeductionAmount FROM VMakerAdvancesDeduction WHERE AccNo = @AccNo";
            var ltData = await db.QueryFirstOrDefaultAsync(ltSql, new { AccNo = accNo });

            if (ltData != null)
            {
                decimal totalTaken = Convert.ToDecimal(ltData.TotalAmountTaken ?? 0);
                decimal totalCleared = Convert.ToDecimal(ltData.TotalAmountCleared ?? 0);
                model.LTBalance = totalTaken - totalCleared;
                model.LTDeductionAmount = Convert.ToDecimal(ltData.ActualDeductionAmount ?? 0);
            }

            const string stSql = @"
                SELECT
                    ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerAdvancesShort WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerPostedBills_STDeductions WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(vsd.Amount, 0))
                              FROM VenderPostedBills_STDeductions vsd
                              INNER JOIN VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
                              WHERE vpb.AccNo = @AccNo), 0)";
            model.STBalance = await db.ExecuteScalarAsync<decimal>(stSql, new { AccNo = accNo });

            return model;
        }

        public async Task SaveTransferAsync(MakerLoanTransferDto dto, string userName, string machineName)
        {
            if (dto.STToClear < 0 || dto.LTToClear < 0)
                throw new InvalidOperationException("Transfer amounts cannot be negative.");
            if (dto.STToClear <= 0 && dto.LTToClear <= 0)
                throw new InvalidOperationException("Please enter a positive transfer amount.");
            if (dto.STToClear > 0 && dto.LTToClear > 0)
                throw new InvalidOperationException("Please transfer in one direction at a time (either S.T → L.T or L.T → S.T, not both simultaneously).");

            using IDbConnection db = new SqlConnection(ConnectionString);
            if (db.State == ConnectionState.Closed) db.Open();
            using var trans = db.BeginTransaction();

            try
            {
                // Server-side balance re-check inside transaction to prevent concurrent over-transfer
                if (dto.STToClear > 0)
                {
                    decimal liveStBalance = await db.ExecuteScalarAsync<decimal>(@"
                        SELECT
                            ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerAdvancesShort WITH (UPDLOCK, HOLDLOCK) WHERE AccNo = @AccNo), 0)
                            - ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerPostedBills_STDeductions WITH (UPDLOCK, HOLDLOCK) WHERE AccNo = @AccNo), 0)
                            - ISNULL((SELECT SUM(ISNULL(vsd.Amount, 0))
                                      FROM VenderPostedBills_STDeductions vsd WITH (UPDLOCK, HOLDLOCK)
                                      INNER JOIN VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
                                      WHERE vpb.AccNo = @AccNo), 0)",
                        new { AccNo = dto.AccNo }, trans);

                    if (dto.STToClear > liveStBalance)
                        throw new InvalidOperationException($"Short Term transfer ({dto.STToClear:N0}) exceeds live balance ({liveStBalance:N0}). Please refresh.");
                }

                if (dto.LTToClear > 0)
                {
                    decimal liveLtBalance = await db.ExecuteScalarAsync<decimal>(@"
                        SELECT
                            ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerAdvances WITH (UPDLOCK, HOLDLOCK) WHERE AccNo = @AccNo AND Type = 1), 0)
                            - ISNULL((SELECT SUM(ISNULL(AmtClrd, 0)) FROM MakerAmtCleared WITH (UPDLOCK, HOLDLOCK) WHERE AccNo = @AccNo), 0)",
                        new { AccNo = dto.AccNo }, trans);

                    if (dto.LTToClear > liveLtBalance)
                        throw new InvalidOperationException($"Long Term transfer ({dto.LTToClear:N0}) exceeds live balance ({liveLtBalance:N0}). Please refresh.");
                }

                string insertMasterSql = @"INSERT INTO MakerLoanTransfer(AccNo_From, AccNo_To, ST_Amt, LT_Amt, UserName, MachineName, Description, DT, DTEntry)
                                            VALUES(@AccNo, @AccNo, @ST_Amt, @LT_Amt, @UserName, @MachineName, @Description, @DT, GETDATE());
                                            SELECT CAST(SCOPE_IDENTITY() as bigint);";

                long mltRefId = await db.ExecuteScalarAsync<long>(insertMasterSql, new
                {
                    AccNo = dto.AccNo,
                    ST_Amt = dto.STToClear,
                    LT_Amt = dto.LTToClear,
                    UserName = userName,
                    MachineName = machineName,
                    Description = dto.Remarks,
                    DT = dto.TransferDate
                }, trans);

                // ── S.T to L.T Transfer ──────────────────────────────
                if (dto.STToClear > 0)
                {
                    string insertStDedSql = @"INSERT INTO MakerPostedBills_STDeductions(MPB_RefID, Amount, AccNo, MLT_RefID)
                                              VALUES(0, @Amount, @AccNo, @MLT_RefID)";
                    await db.ExecuteAsync(insertStDedSql, new { Amount = dto.STToClear, AccNo = dto.AccNo, MLT_RefID = mltRefId }, trans);

                    string insertLtAdvSql = @"INSERT INTO MakerAdvances(AccNo, DT, Type, Description, Amount, DAmount, AmountCleared, AccVoucherNo, MLT_RefID)
                                              VALUES(@AccNo, @DT, 1, @Description, @Amount, @DAmount, 0, '', @MLT_RefID)";
                    await db.ExecuteAsync(insertLtAdvSql, new
                    {
                        AccNo = dto.AccNo,
                        DT = dto.TransferDate,
                        Description = dto.Remarks,
                        Amount = dto.STToClear,
                        DAmount = dto.NewLTDeductionAmount,
                        MLT_RefID = mltRefId
                    }, trans);
                }

                // ── L.T to S.T Transfer ──────────────────────────────
                if (dto.LTToClear > 0)
                {
                    string insertLtClrdSql = @"INSERT INTO MakerAmtCleared(AccNo, DT, AmtClrd, MLT_RefID)
                                               VALUES(@AccNo, @DT, @AmtClrd, @MLT_RefID)";
                    await db.ExecuteAsync(insertLtClrdSql, new { AccNo = dto.AccNo, DT = dto.TransferDate, AmtClrd = dto.LTToClear, MLT_RefID = mltRefId }, trans);

                    string insertStAdvSql = @"INSERT INTO MakerAdvancesShort(AccNo, DT, Description, Amount, AmountCleared, AccVoucherNo, MLT_RefID)
                                              VALUES(@AccNo, @DT, @Description, @Amount, 0, '', @MLT_RefID)";
                    await db.ExecuteAsync(insertStAdvSql, new
                    {
                        AccNo = dto.AccNo,
                        DT = dto.TransferDate,
                        Description = dto.Remarks,
                        Amount = dto.LTToClear,
                        MLT_RefID = mltRefId
                    }, trans);
                }

                trans.Commit();
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }
    }
}
