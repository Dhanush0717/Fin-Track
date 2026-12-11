using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;

namespace FinTrackWebApp.Models
{
    public class ExpenseDto
    {
        public string Id { get; set; } = string.Empty;

        [Required]
        public string Title { get; set; } = string.Empty;

        [Required]
        public string Category { get; set; } = string.Empty;

        [Range(0.01, 100000000)]
        public decimal Amount { get; set; }

        [Required]
        public string Date { get; set; } = string.Empty;

        public string Notes { get; set; } = string.Empty;
    }

    public class CreateExpenseRequest
    {
        public string LedgerKey { get; set; } = "corporate";
        public bool SyncAll { get; set; }

        [Required]
        public string Title { get; set; } = string.Empty;

        [Required]
        public string Category { get; set; } = string.Empty;

        [Range(0.01, 100000000)]
        public decimal Amount { get; set; }

        [Required]
        public string Date { get; set; } = string.Empty;

        public string Notes { get; set; } = string.Empty;
    }

    public class AllLedgersResponse
    {
        public List<ExpenseDto> Corporate { get; set; } = new();
        public List<ExpenseDto> PettyCash { get; set; } = new();
        public List<ExpenseDto> CloudWallet { get; set; } = new();
    }
}
