using Dapper;
using DataAccessLibrary.Interface.Accounts;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Microsoft.Extensions.Configuration;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;

namespace DataAccessLibrary.DAC.Accounts
{
    public class MakerShortTermLoanDataAccess : IMakerShortTermLoanDataAccess
    {
        private readonly IConfiguration _config;
        private readonly IVouchersDataAccess _vouchersDataAccess;

        public MakerShortTermLoanDataAccess(IConfiguration config, IVouchersDataAccess vouchersDataAccess)
        {
            _config = config;
            _vouchersDataAccess = vouchersDataAccess;
        }

        private string ConnectionString => _config.GetConnectionString("DefaultConnection");


        public async Task<List<MakerAccountModel>> GetMakerAccountsAsync()
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT VendID, AccNo, ISNULL(MakerNo, '') AS MakerNo, AccTitle AS MakerName, AccTitle
                           FROM VVendersAndMakers 
                           WHERE AccNo IS NOT NULL AND AccNo <> '' 
                           ORDER BY AccTitle";

            var list = (await db.QueryAsync<MakerAccountModel>(sql)).ToList();
            return list;
        }



        public async Task<decimal> GetMakerShortTermBalanceAsync(string accNo)
        {
            if (string.IsNullOrWhiteSpace(accNo)) return 0m;

            using IDbConnection db = new SqlConnection(ConnectionString);
            const string sql = @"
                SELECT
                    ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerAdvancesShort WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(Amount, 0)) FROM MakerPostedBills_STDeductions WHERE AccNo = @AccNo), 0)
                    - ISNULL((SELECT SUM(ISNULL(vsd.Amount, 0))
                              FROM VenderPostedBills_STDeductions vsd
                              INNER JOIN VenderPostedBills vpb ON vpb.EntryID = vsd.VPB_RefID
                              WHERE vpb.AccNo = @AccNo), 0)";

            return await db.ExecuteScalarAsync<decimal>(sql, new { AccNo = accNo });
        }

        public async Task<List<MakerMasterPoModel>> GetMakerMasterPOsAsync(long vendId, string accNo)
        {
            if (string.IsNullOrWhiteSpace(accNo)) return new List<MakerMasterPoModel>();

            using IDbConnection db = new SqlConnection(ConnectionString);
            string sql = @"SELECT DISTINCT MasterPONo, CAST(0 AS BIT) AS IsVendorPo
                           FROM VendIssued
                           WHERE (VendID = @VendId OR VendID = (SELECT TOP 1 VendID FROM Makers WHERE AccNo = @AccNo))
                             AND MasterPONo IS NOT NULL AND MasterPONo <> ''
                           UNION
                           SELECT DISTINCT OrderNo AS MasterPONo, CAST(1 AS BIT) AS IsVendorPo
                           FROM VendOrders
                           WHERE (VendID = @AccNo OR VendID = CAST(@VendId AS nvarchar))
                             AND OrderNo IS NOT NULL AND OrderNo <> ''
                           ORDER BY MasterPONo";

            var pos = (await db.QueryAsync<MakerMasterPoModel>(sql, new { VendId = vendId, AccNo = accNo })).ToList();
            return pos;
        }


        public async Task<MakerMasterPoModel> GetMasterPoDetailsAsync(string masterPoNo, bool isVendor, long vendId = 0, string? accNo = null)
        {
            if (string.IsNullOrWhiteSpace(masterPoNo)) return new MakerMasterPoModel();

            using IDbConnection db = new SqlConnection(ConnectionString);

            decimal poValue;
            if (isVendor)
            {
                poValue = await db.ExecuteScalarAsync<decimal>(
                    @"SELECT ISNULL(SUM(vod.Qty * vod.Rate), 0)
                      FROM VendOrderDetail vod
                      INNER JOIN VendOrders vo ON vo.OrderNo = vod.OrderNo
                      WHERE vo.OrderNo = @MasterPONo
                        AND (@AccNo IS NULL OR vo.VendID = @AccNo OR vo.VendID = CAST(@VendId AS nvarchar))",
                    new { MasterPONo = masterPoNo, VendId = vendId, AccNo = string.IsNullOrWhiteSpace(accNo) ? null : accNo });
            }
            else
            {
                poValue = await db.ExecuteScalarAsync<decimal>(
                    @"SELECT ISNULL(SUM(vd.IssQty * vd.Rate), 0)
                      FROM VendIssdDetail vd
                      INNER JOIN VendIssued vi ON vi.EntryID = vd.RefID
                      WHERE vi.MasterPONo = @MasterPONo
                        AND (@AccNo IS NULL OR vi.VendID = @VendId OR vi.VendID = (SELECT TOP 1 VendID FROM Makers WHERE AccNo = @AccNo))",
                    new { MasterPONo = masterPoNo, VendId = vendId, AccNo = string.IsNullOrWhiteSpace(accNo) ? null : accNo });
            }

            string ltSql = @"SELECT ISNULL(SUM(Amount), 0) FROM MakerAdvances
                             WHERE MasterPONo = @MasterPONo AND (@AccNo IS NULL OR AccNo = @AccNo)";
            decimal ltTaken = await db.ExecuteScalarAsync<decimal>(ltSql, new
            {
                MasterPONo = masterPoNo,
                AccNo = string.IsNullOrWhiteSpace(accNo) ? null : accNo
            });

            string stSql = @"SELECT ISNULL(SUM(Amount), 0) FROM MakerAdvancesShort
                             WHERE MasterPONo = @MasterPONo AND (@AccNo IS NULL OR AccNo = @AccNo)";
            decimal stTaken = await db.ExecuteScalarAsync<decimal>(stSql, new
            {
                MasterPONo = masterPoNo,
                AccNo = string.IsNullOrWhiteSpace(accNo) ? null : accNo
            });

            return new MakerMasterPoModel
            {
                MasterPONo = masterPoNo,
                IsVendorPo = isVendor,
                POValue = poValue,
                LTTaken = ltTaken,
                STTaken = stTaken
            };
        }


        public async Task<string> SaveMakerShortTermLoanAsync(MakerShortTermLoanDto dto, VoucherViewModel? voucher)
        {
            using IDbConnection db = new SqlConnection(ConnectionString);
            db.Open();
            using var trans = db.BeginTransaction();
            try
            {
                string vchrNo = string.Empty;

                if (voucher != null)
                {
                    long nextSNo = await _vouchersDataAccess.GetNextSNo(voucher.DT, "Vouchers", db, trans);
                    foreach (var line in voucher.LineItems)
                    {
                        line.SNo = nextSNo++;
                        line.VDate = voucher.DT;
                        line.Balance = 0;
                        line.CSNo = 0;
                    }
                    vchrNo = await _vouchersDataAccess.ExecuteVoucherSave(voucher, db, trans);
                }

                string sql = @"INSERT INTO MakerAdvancesShort(AccNo, DT, Description, Amount, AmountCleared, AccVoucherNo, MasterPONo)
                               VALUES(@AccNo, @DT, @Description, @Amount, 0, @AccVoucherNo, @MasterPONo)";

                await db.ExecuteAsync(sql, new
                {
                    AccNo = dto.AccNo,
                    DT = dto.IssueDate,
                    Description = dto.Description,
                    Amount = dto.Amount,
                    AccVoucherNo = vchrNo,
                    MasterPONo = dto.MasterPONo
                }, trans);

                trans.Commit();
                return vchrNo;
            }
            catch
            {
                trans.Rollback();
                throw;
            }
        }
    }
}
