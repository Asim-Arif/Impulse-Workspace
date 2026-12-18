using DataAccessLibrary.Interface.Setup;
using DataAccessLibrary.Models.ViewModels.Accounts;
using Impulse.Services;
using Impulse.Services.WorkflowTasks;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Authorization;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Claims;
using System.Text.Json;
using System.Threading.Tasks;

namespace Impulse.Pages.Accounts
{
    public partial class VoucherCreationApproval : ComponentBase
    {
        [Inject] private IWorkflowTaskEngine WorkflowTaskEngine { get; set; } = default!;
        [Inject] private IUserRoleDataAccess UserRoleDataAccess { get; set; } = default!;
        [Inject] private IUserDataAccess UserDataAccess { get; set; } = default!;
        [Inject] private AuthenticationStateProvider AuthStateProvider { get; set; } = default!;
        [Inject] private INotificationService NotificationService { get; set; } = default!;
        [Inject] private IReportNavigationService ReportNavigationService { get; set; } = default!;

        [Parameter] public int? RequestId { get; set; }

        private bool IsLoading { get; set; } = true;
        private bool IsProcessing { get; set; } = false;
        private bool CanApprove { get; set; } = false;
        private string ApproverRole { get; set; } = "Director";
        private string CurrentUserName { get; set; } = "System";

        private string ActiveTab { get; set; } = "Pending";
        private string TypeFilter { get; set; } = "All";
        private string SearchText { get; set; } = string.Empty;
        private string ReviewRemarks { get; set; } = string.Empty;

        private List<PendingVoucherApprovalModel> PendingRequests { get; set; } = new();
        private List<PendingVoucherApprovalModel> HistoryRequests { get; set; } = new();
        private PendingVoucherApprovalModel? SelectedRequest { get; set; }

        private string DetailPayee { get; set; } = string.Empty;
        private string DetailNotes { get; set; } = string.Empty;
        private List<ApprovalLinePreview> DetailLines { get; set; } = new();

        private class ApprovalLinePreview
        {
            public string AccNo { get; set; } = string.Empty;
            public string AccTitle { get; set; } = string.Empty;
            public string Description { get; set; } = string.Empty;
            public decimal Debit { get; set; }
            public decimal Credit { get; set; }
        }

        private IEnumerable<PendingVoucherApprovalModel> DisplayedRows
        {
            get
            {
                var source = ActiveTab == "Pending" ? PendingRequests : HistoryRequests;
                if (TypeFilter != "All")
                    source = source.Where(x => string.Equals(x.VoucherType, TypeFilter, StringComparison.OrdinalIgnoreCase)).ToList();

                if (!string.IsNullOrWhiteSpace(SearchText))
                {
                    var term = SearchText.Trim();
                    source = source.Where(x =>
                        x.RequestID.ToString().Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        x.Summary.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        x.RequestedBy.Contains(term, StringComparison.OrdinalIgnoreCase) ||
                        (x.ChequeNo != null && x.ChequeNo.Contains(term, StringComparison.OrdinalIgnoreCase)) ||
                        (x.PostedVchrNo != null && x.PostedVchrNo.Contains(term, StringComparison.OrdinalIgnoreCase))
                    ).ToList();
                }
                return source;
            }
        }

        protected override async Task OnInitializedAsync()
        {
            await ResolveApproverAccessAsync();
            await LoadQueueAsync();

            if (RequestId.HasValue && RequestId.Value > 0)
            {
                await SelectRequestAsync(RequestId.Value);
            }
        }

        protected override async Task OnParametersSetAsync()
        {
            if (RequestId.HasValue && RequestId.Value > 0 && SelectedRequest?.RequestID != RequestId.Value)
            {
                await SelectRequestAsync(RequestId.Value);
            }
        }

        private async Task ResolveApproverAccessAsync()
        {
            try
            {
                var authState = await AuthStateProvider.GetAuthenticationStateAsync();
                var user = authState.User;
                CurrentUserName = user?.Identity?.Name ?? "System";

                var wfConfig = await WorkflowTaskEngine.GetWorkflowConfigAsync("VoucherCreation");
                ApproverRole = !string.IsNullOrWhiteSpace(wfConfig?.ApproverRole) ? wfConfig.ApproverRole : "Director";

                var roles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (user != null)
                {
                    foreach (var claim in user.FindAll(ClaimTypes.Role))
                        roles.Add(claim.Value);
                }

                var dbUser = await UserDataAccess.GetUserByUserNameAsync(CurrentUserName);
                if (dbUser != null)
                {
                    var dbRoles = await UserRoleDataAccess.GetRolesByUserIdAsync(dbUser.UserID);
                    if (dbRoles != null)
                    {
                        foreach (var r in dbRoles) roles.Add(r);
                    }
                }

                CanApprove = roles.Contains(ApproverRole)
                    || roles.Contains("Director")
                    || roles.Contains("Admin")
                    || roles.Contains("Administrator")
                    || string.Equals(CurrentUserName, "Administrator", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                CanApprove = false;
            }
        }

        private async Task LoadQueueAsync()
        {
            IsLoading = true;
            await InvokeAsync(StateHasChanged);
            try
            {
                PendingRequests = await WorkflowTaskEngine.GetPendingVoucherCreationRequestsAsync();
                HistoryRequests = await WorkflowTaskEngine.GetVoucherCreationHistoryAsync(100);
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private async Task SelectRequestAsync(int requestId)
        {
            IsLoading = true;
            ReviewRemarks = string.Empty;
            DetailLines.Clear();
            DetailPayee = string.Empty;
            DetailNotes = string.Empty;
            await InvokeAsync(StateHasChanged);

            try
            {
                SelectedRequest = await WorkflowTaskEngine.GetVoucherCreationRequestDetailsAsync(requestId);
                if (SelectedRequest != null && !string.IsNullOrWhiteSpace(SelectedRequest.PayloadJson))
                {
                    if (string.Equals(SelectedRequest.VoucherType, "ADJ", StringComparison.OrdinalIgnoreCase))
                    {
                        var adj = JsonSerializer.Deserialize<Vouchers_Main_Model>(SelectedRequest.PayloadJson);
                        if (adj != null)
                        {
                            DetailNotes = adj.Remarks ?? string.Empty;
                            DetailLines = adj.LineItems.Select(l => new ApprovalLinePreview
                            {
                                AccNo = l.AccNo ?? string.Empty,
                                AccTitle = l.AccTitle ?? string.Empty,
                                Description = l.Description ?? string.Empty,
                                Debit = l.Debit,
                                Credit = l.Credit
                            }).ToList();
                        }
                    }
                    else
                    {
                        var vm = JsonSerializer.Deserialize<VoucherViewModel>(SelectedRequest.PayloadJson);
                        if (vm != null)
                        {
                            DetailPayee = vm.Payee ?? vm.ChequeDetails?.Payee ?? string.Empty;
                            DetailNotes = vm.Notes ?? string.Empty;
                            DetailLines = vm.LineItems.Select(l => new ApprovalLinePreview
                            {
                                AccNo = l.AccNo ?? string.Empty,
                                AccTitle = l.AccTitle ?? string.Empty,
                                Description = l.Description ?? string.Empty,
                                Debit = l.Debit,
                                Credit = l.Credit
                            }).ToList();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Load Error", ex.Message);
            }
            finally
            {
                IsLoading = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private void ClearSelection()
        {
            SelectedRequest = null;
            DetailLines.Clear();
            ReviewRemarks = string.Empty;
        }

        private async Task ApproveSelectedAsync()
        {
            if (IsProcessing || SelectedRequest == null) return;

            IsProcessing = true;
            await InvokeAsync(StateHasChanged);
            try
            {
                var (success, postedVchrNo, message) = await WorkflowTaskEngine.ApproveVoucherCreationAsync(
                    SelectedRequest.RequestID, CurrentUserName, ReviewRemarks);

                if (success)
                {
                    NotificationService.ShowSuccess("Voucher Approved & Posted", message);
                    await LoadQueueAsync();
                    await SelectRequestAsync(SelectedRequest.RequestID);
                }
                else
                {
                    NotificationService.ShowError("Approval Failed", message);
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Approval Error", ex.Message);
            }
            finally
            {
                IsProcessing = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private async Task RejectSelectedAsync()
        {
            if (SelectedRequest == null) return;
            if (string.IsNullOrWhiteSpace(ReviewRemarks))
            {
                NotificationService.ShowWarning("Reason Required", "Please enter a rejection reason in Remarks.");
                return;
            }

            IsProcessing = true;
            await InvokeAsync(StateHasChanged);
            try
            {
                bool ok = await WorkflowTaskEngine.RejectVoucherCreationAsync(
                    SelectedRequest.RequestID, CurrentUserName, ReviewRemarks.Trim());

                if (ok)
                {
                    NotificationService.ShowInformation("Voucher Rejected", $"Request #REQ-{SelectedRequest.RequestID} has been rejected.");
                    await LoadQueueAsync();
                    await SelectRequestAsync(SelectedRequest.RequestID);
                }
                else
                {
                    NotificationService.ShowError("Rejection Failed", "Unable to reject this voucher request.");
                }
            }
            catch (Exception ex)
            {
                NotificationService.ShowError("Rejection Error", ex.Message);
            }
            finally
            {
                IsProcessing = false;
                await InvokeAsync(StateHasChanged);
            }
        }

        private async Task PrintPostedVoucher(string vchrNo)
        {
            await ReportNavigationService.PrintVoucher(vchrNo);
        }

        private static string GetStatusBadgeClass(string status) => status switch
        {
            "Approved" => "bg-success",
            "Rejected" => "bg-danger",
            _ => "bg-warning text-dark"
        };
    }
}
