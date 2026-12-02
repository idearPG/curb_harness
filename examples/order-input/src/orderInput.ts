/**
 * 订货录入 —— 由 GOR100010M10 规格书投影而来。
 *
 * 每个函数块上方的 Curb-Trace 标记指向规格书条目 ID，
 * `curb trace` 用它计算双向覆盖率。
 * 这里只保留骨架，用于演示「文档 → 代码」的对应关系，不是可运行实现。
 */

// Curb-Trace: GOR100010M10/6.1
export async function onInit(ctx: Context): Promise<void> {
  const { operatorId, businessDate, mode } = ctx.params;

  // Curb-Trace: GOR100010M10/7.No.1
  const suppliers = await shiiRepo.findActiveOrderByCode();
  ctx.view.setSupplierOptions(suppliers);

  ctx.view.clear("supplier", "deliveryDate", "orderNo");
  ctx.view.clearDetail();
  ctx.view.setTotal(0);
  ctx.view.setEnabled("delete", false);
  ctx.view.setEnabled("submitApproval", false);

  if (mode === "REFER") {
    ctx.view.disableAllEditable();
    ctx.view.hide("register", "delete", "submitApproval");
  }
}

// Curb-Trace: GOR100010M10/6.2
export async function onQuery(ctx: Context): Promise<void> {
  const { supplier, deliveryDate, orderNo } = ctx.filters;

  // Curb-Trace: GOR100010M10/5.1-5
  if (orderNo && !/^\d{12}$/.test(orderNo)) {
    ctx.message("MSG-ORD-008");
    ctx.view.focus("orderNo");
    return;
  }

  // Curb-Trace: GOR100010M10/7.No.2
  const headers = await headerRepo.findByCondition({ supplier, deliveryDate, orderNo }, {
    order: "orderNo DESC",
  });

  if (headers.length === 0) {
    ctx.message("MSG-ORD-010");
    ctx.view.clearDetail();
    ctx.view.setTotal(0);
    ctx.view.setEnabled("delete", false);
    ctx.view.setEnabled("submitApproval", false);
    return;
  }

  const rows: DetailRow[] = [];
  for (const h of headers) {
    // Curb-Trace: GOR100010M10/7.No.3
    const details = await detailRepo.findByOrderNo(h.orderNo);
    rows.push(...details);
  }

  ctx.view.setDetail(rows, { pageSize: 50, page: 1 });
  ctx.view.setTotal(sumAmount(rows));
  ctx.view.setEnabled("submitApproval", true);
}

// Curb-Trace: GOR100010M10/6.3
export async function onShohinBlur(ctx: Context, row: DetailRow): Promise<void> {
  if (!row.shohinCd) {
    row.shohinName = "";
    row.unitPrice = 0;
    row.amount = 0;
    ctx.view.recalcTotal();
    return;
  }

  // Curb-Trace: GOR100010M10/7.No.4
  const shohin = await shohinRepo.findByCode(row.shohinCd);
  if (!shohin) {
    row.shohinName = "";
    row.unitPrice = 0;
    row.amount = 0;
    ctx.message("MSG-ORD-002", row.shohinCd);
    ctx.view.focusCell(row, "shohinCd");
    return;
  }

  row.shohinName = shohin.name;
  row.unitPrice = shohin.standardPrice;
  row.amount = row.quantity * row.unitPrice;
  ctx.view.recalcTotal();
}

// Curb-Trace: GOR100010M10/6.4
export async function onRegister(ctx: Context): Promise<void> {
  // Curb-Trace: GOR100010M10/5.1
  const errors = validateAll(ctx);
  if (errors.length > 0) {
    ctx.showErrors(errors);
    return;
  }

  // Curb-Trace: GOR100010M10/6.4.2
  const orderNo = await numberService.generate({ prefix: "OR", businessDate: ctx.params.businessDate });

  await tx(async () => {
    // Curb-Trace: GOR100010M10/7.No.5
    await headerRepo.insert({
      orderNo,
      supplier: ctx.filters.supplier,
      deliveryDate: ctx.filters.deliveryDate,
      status: 0,
      deleted: 0,
      version: 1,
      createdBy: ctx.params.operatorId,
      createdAt: ctx.now,
    });

    // Curb-Trace: GOR100010M10/7.No.6
    for (let i = 0; i < ctx.view.detailRows.length; i++) {
      const r = ctx.view.detailRows[i];
      await detailRepo.insert({
        orderNo,
        lineNo: i + 1,
        shohinCd: r.shohinCd,
        quantity: r.quantity,
        unitPrice: r.unitPrice,
        amount: r.amount,
        deleted: 0,
      });
    }
  });

  ctx.message("MSG-ORD-011", orderNo);
  await onQuery(ctx);
}

// Curb-Trace: GOR100010M10/6.5
export async function onSubmitApproval(ctx: Context): Promise<void> {
  const selected = ctx.view.selectedRow();
  if (!selected) {
    ctx.message("MSG-ORD-015");
    return;
  }

  const errors = validateAll(ctx);
  if (errors.length > 0) {
    ctx.showErrors(errors);
    return;
  }

  // Curb-Trace: GOR100010M10/7.No.7
  const affected = await headerRepo.updateWithVersion(selected.orderNo, selected.version, {
    status: 1,
    version: selected.version + 1,
    updatedBy: ctx.params.operatorId,
    updatedAt: ctx.now,
  });

  if (affected === 0) {
    ctx.message("MSG-ORD-009");
    return;
  }

  await approvalClient.apply(selected.orderNo);
  ctx.message("MSG-ORD-016");
  ctx.view.setEnabled("submitApproval", false);
}

function sumAmount(rows: DetailRow[]): number {
  return rows.reduce((acc, r) => acc + (r.amount ?? 0), 0);
}