using System;
using System.Collections.Generic;
using System.Runtime.Versioning;
using FinTrackWebApp.Models;
using FinTrackWebApp.Services;
using Microsoft.AspNetCore.Mvc;

namespace FinTrackWebApp.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    [SupportedOSPlatform("windows")]
    public class ExpensesController : ControllerBase
    {
        private readonly FinTrackDbService _db;

        public ExpensesController(FinTrackDbService db)
        {
            _db = db;
        }

        [HttpGet]
        public IActionResult GetAll()
        {
            try
            {
                return Ok(_db.GetAllLedgers());
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { error = ex.Message });
            }
        }

        [HttpPost]
        public IActionResult Create([FromBody] CreateExpenseRequest req)
        {
            if (!ModelState.IsValid)
                return BadRequest(ModelState);

            try
            {
                if (req.SyncAll)
                {
                    var ids = new Dictionary<string, string>
                    {
                        ["corporate"] = _db.InsertExpense("corporate", req),
                        ["petty_cash"] = _db.InsertExpense("petty_cash", req),
                        ["cloud_wallet"] = _db.InsertExpense("cloud_wallet", req)
                    };
                    return Ok(new { syncAll = true, ids });
                }

                string newId = _db.InsertExpense(req.LedgerKey, req);
                return Ok(new { syncAll = false, id = newId, ledgerKey = req.LedgerKey });
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { error = ex.Message });
            }
        }

        [HttpPut("{ledgerKey}/{id:int}")]
        public IActionResult Update(string ledgerKey, int id, [FromBody] ExpenseDto req)
        {
            if (!ModelState.IsValid)
                return BadRequest(ModelState);

            try
            {
                _db.UpdateExpense(ledgerKey, id, req);
                return Ok(new { updated = true });
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { error = ex.Message });
            }
        }

        [HttpDelete("{ledgerKey}/{id:int}")]
        public IActionResult Delete(string ledgerKey, int id)
        {
            try
            {
                _db.DeleteExpense(ledgerKey, id);
                return Ok(new { deleted = true });
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { error = ex.Message });
            }
        }
    }
}
