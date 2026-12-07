/* ==========================================================================
   Invoice form — line items, live extensions and totals
   Mirrors the server-side maths in app.py::_parse_invoice_form
   ========================================================================== */
(function () {
  "use strict";

  var form = document.getElementById("invoice-form");
  var tbody = document.getElementById("items");
  if (!form || !tbody) return;

  var vatRate = parseFloat(form.getAttribute("data-vat") || "0") || 0;
  var outSub = document.getElementById("sum-subtotal");
  var outVat = document.getElementById("sum-vat");
  var outTotal = document.getElementById("sum-total");
  var outCount = document.getElementById("sum-count");

  /* optional product lookup for price autofill */
  var products = [];
  try { products = JSON.parse(form.getAttribute("data-products") || "[]"); } catch (e) { products = []; }

  function money(n) {
    return (Number(n) || 0).toLocaleString("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
  }

  function rowOf(el) { return el.closest("tr"); }

  function recalcRow(tr) {
    var price = parseFloat(tr.querySelector('[name="price[]"]').value) || 0;
    var qty = parseFloat(tr.querySelector('[name="qty[]"]').value) || 0;
    var ext = price * qty;
    var cell = tr.querySelector(".cell-ext");
    if (cell) cell.textContent = money(ext);
    return ext;
  }

  function recalcAll() {
    var subtotal = 0;
    var rows = tbody.querySelectorAll("tr");
    rows.forEach(function (tr, i) {
      var no = tr.querySelector(".row-no");
      if (no) no.textContent = i + 1;
      subtotal += recalcRow(tr);
    });
    var vat = subtotal * vatRate / 100;
    if (outSub) outSub.textContent = money(subtotal);
    if (outVat) outVat.textContent = money(vat);
    if (outTotal) outTotal.textContent = money(subtotal + vat);
    if (outCount) outCount.textContent = rows.length;
  }

  function findPrice(value) {
    var v = (value || "").trim().toLowerCase();
    if (!v) return null;
    for (var i = 0; i < products.length; i++) {
      var p = products[i];
      if ((p.code || "").toLowerCase() === v || (p.description || "").toLowerCase() === v) {
        return p.price;
      }
    }
    return null;
  }

  tbody.addEventListener("input", function (e) {
    if (e.target.matches('[name="price[]"], [name="qty[]"]')) recalcAll();
  });

  tbody.addEventListener("change", function (e) {
    if (!e.target.matches('[name="item_code[]"], [name="description[]"]')) return;
    var tr = rowOf(e.target);
    var priceInput = tr.querySelector('[name="price[]"]');
    if (!priceInput) return;
    var current = parseFloat(priceInput.value) || 0;
    if (current > 0) return; // never overwrite a figure the user typed
    var found = findPrice(e.target.value);
    if (found !== null) {
      priceInput.value = found;
      recalcAll();
    }
  });

  function addLine() {
    var tr = document.createElement("tr");
    tr.innerHTML =
      '<td class="col-num row-no"></td>' +
      '<td class="col-code"><input class="input" name="item_code[]" list="codes" autocomplete="off"></td>' +
      '<td><input class="input" name="description[]" list="descs" autocomplete="off" required></td>' +
      '<td class="col-price"><input class="input num" name="price[]" type="number" step="0.01" min="0" value="0"></td>' +
      '<td class="col-qty"><input class="input num" name="qty[]" type="number" step="0.01" min="0" value="1"></td>' +
      '<td class="cell-ext num">0.00</td>' +
      '<td class="col-del"><button type="button" class="btn btn-ghost btn-icon btn-sm remove-line" aria-label="Remove line">' +
      '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>' +
      '</button></td>';
    tbody.appendChild(tr);
    var first = tr.querySelector('[name="item_code[]"]');
    if (first) first.focus();
    recalcAll();
  }

  function removeLine(btn) {
    var rows = tbody.querySelectorAll("tr");
    if (rows.length <= 1) return; // keep at least one line
    rowOf(btn).remove();
    recalcAll();
  }

  document.querySelectorAll("[data-add-line]").forEach(function (btn) {
    btn.addEventListener("click", addLine);
  });

  tbody.addEventListener("click", function (e) {
    var btn = e.target.closest(".remove-line");
    if (btn) removeLine(btn);
  });

  recalcAll();
})();
