using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using DataAccessLibrary.Interface.Stock;
using DataAccessLibrary.Models.ViewModels.Stock;
using Impulse.Services.Setup;
using Impulse.Services.WorkflowTasks;
using Microsoft.Extensions.Logging;

namespace Impulse.Services.Stock
{
    public class PpcStockAdjustmentService : IPpcStockAdjustmentService
    {
        private readonly IPpcStockAdjustmentDataAccess _dataAccess;
        private readonly IWorkflowTaskEngine _workflowTaskEngine;
        private readonly IAuditLogService _auditLog;
        private readonly ILogger<PpcStockAdjustmentService> _logger;

        public PpcStockAdjustmentService(
            IPpcStockAdjustmentDataAccess dataAccess,
            IWorkflowTaskEngine workflowTaskEngine,
            IAuditLogService auditLog,
            ILogger<PpcStockAdjustmentService> logger)
        {
            _dataAccess = dataAccess;
            _workflowTaskEngine = workflowTaskEngine;
            _auditLog = auditLog;
            _logger = logger;
        }

        public async Task<PpcStockAdjustmentOrderHeaderModel?> GetOrderHeaderAsync(string orderNo)
        {
            return await _dataAccess.GetOrderHeaderAsync(orderNo);
        }

        public async Task<List<PpcStockAdjustmentOrderHeaderModel>> GetActiveOrdersWithStockPlanningAsync()
        {
            return await _dataAccess.GetActiveOrdersWithStockPlanningAsync();
        }

        public async Task<List<PpcStockAdjustmentPlannedItemModel>> GetPlannedStockItemsAsync(string orderNo)
        {
            var items = await _dataAccess.GetPlannedStockItemsAsync(orderNo);

            foreach (var item in items)
            {
                item.Processes = await _dataAccess.GetProcessesForItemAsync(item.ItemID);
                if (item.Processes.Any() && !item.SelectedProcessId.HasValue)
                {
                    item.SelectedProcessId = item.Processes.First().ProcessID;
                }

                item.AvailableShelfLots = await _dataAccess.GetAvailableShelfLotsAsync(item.ItemID);

                // Auto-allocate initial quantities
                await AutoAllocateStockAsync(item);
            }

            return items;
        }

        public Task AutoAllocateStockAsync(PpcStockAdjustmentPlannedItemModel item, bool resetToMax = true)
        {
            if (item == null) return Task.CompletedTask;

            int maxIssuable = Math.Min(item.RemainingQtyToIssue, (int)item.AvailableInHandQty);
            if (maxIssuable < 0) maxIssuable = 0;

            if (resetToMax)
            {
                item.AdjQty = maxIssuable;
            }
            else
            {
                item.AdjQty = Math.Max(0, Math.Min(item.AdjQty, maxIssuable));
            }

            item.Allocations = new List<PpcStockShelfAllocationModel>();

            if (item.AdjQty <= 0) return Task.CompletedTask;

            int remainingNeeded = item.AdjQty;
            foreach (var lot in item.AvailableShelfLots.OrderBy(l => l.Batch_No))
            {
                if (remainingNeeded <= 0) break;

                int canTake = Math.Min(remainingNeeded, (int)lot.NetAvailableQty);
                if (canTake > 0)
                {
                    item.Allocations.Add(new PpcStockShelfAllocationModel
                    {
                        Shelf_RefID = lot.Shelf_RefID,
                        StoreName = lot.StoreName,
                        RackNo = lot.RackNo,
                        ShelfNo = lot.ShelfNo,
                        LotNo = lot.LotNo,
                        Batch_No = lot.Batch_No,
                        Mill_Certificate_No = lot.Mill_Certificate_No,
                        RCV_ISD_RefID = lot.RCV_ISD_RefID,
                        NetAvailableQty = lot.NetAvailableQty,
                        AllocatedQty = canTake
                    });
                    remainingNeeded -= canTake;
                }
            }

            return Task.CompletedTask;
        }

        public async Task<PpcStockAdjustmentResultModel> SaveStockAdjustmentAsync(PpcStockAdjustmentSubmissionModel submission)
        {
            var result = await _dataAccess.SaveStockAdjustmentAsync(submission);

            if (result.Success)
            {
                int totalAdj = submission.Items?.Sum(i => i.AdjQty) ?? 0;
                await _auditLog.LogCreateAsync("Stock", "StockOrderAdjustments", submission.OrderNo,
                    new Dictionary<string, object?>
                    {
                        ["OrderNo"] = submission.OrderNo,
                        ["AdjustmentDate"] = submission.AdjustmentDate,
                        ["ItemCount"] = submission.Items?.Count ?? 0,
                        ["TotalAdjustedQty"] = totalAdj,
                        ["GeneratedLotsCount"] = result.GeneratedLots?.Count ?? 0
                    },
                    $"Issued Finish Stock against PPC Plan for Order '{submission.OrderNo}' ({submission.Items?.Count ?? 0} item(s), Total: {totalAdj:N0} pcs)");
                try
                {
                    // Check if all planned stock items for this order are fulfilled
                    var plannedItems = await _dataAccess.GetPlannedStockItemsAsync(submission.OrderNo);
                    var remainingPending = plannedItems.Sum(i => i.RemainingQtyToIssue);

                    if (remainingPending == 0)
                    {
                        await _workflowTaskEngine.CompleteRoleTaskAsync(
                            "CustomerOrder",
                            submission.OrderNo,
                            "Stock",
                            submission.UserName,
                            $"Stock order adjustment completed for Order #{submission.OrderNo}."
                        );
                        _logger.LogInformation("Stock task completed for Order #{OrderNo} following stock adjustment.", submission.OrderNo);
                    }
                    else
                    {
                        _logger.LogInformation("Order #{OrderNo} has {Remaining} remaining stock units to be adjusted.", submission.OrderNo, remainingPending);
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Failed to complete workflow task for Stock on Order #{OrderNo}", submission.OrderNo);
                }
            }

            return result;
        }
    }
}
