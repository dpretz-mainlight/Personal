-- Base UES Aging Report — canonical SQL
-- Parameterized by {item_id} and {last_bc}. Run in 500-row batches, keyset-paginated on b.id.
-- First batch: {last_bc} = 0. Subsequent batches: {last_bc} = last returned b.id.
--
-- DO NOT remove any of the "b2.item_id = {item_id}" pre-filters inside the
-- subqueries — the unfiltered UNION times out on the 60s MCP limit.
-- DO NOT replace MAX(created) with MAX(id) in scan-out / scan-in subqueries —
-- mli_scan_outs.id is a UUID (varchar(36)), sorts lexicographically, wrong row.
-- DO NOT add a repair_open row without the r2.repair_completed = 0 guard — a
-- completed same-day repair can have ri.created > r.repair_completed_date,
-- which flips the status from Repaired to Repairing if unguarded.

SELECT b.id AS barcode, DATE(b.created) AS b_created, b.serialnum,
  latest_order.rental_contract_number AS order_num,
  DATE(latest_order.date_receive) AS returns,
  i.description,
  CASE COALESCE(s.title,'')
    WHEN 'NJ' THEN 'New Jersey' WHEN 'NV' THEN 'Nevada' WHEN 'DE' THEN 'Delaware'
    ELSE COALESCE(s.title,'') END AS site,
  base.cost_per_unit AS base_cost, i.purchase_cost, i.useful_life_months,
  DATEDIFF(CURDATE(), DATE(b.created)) AS age_days,
  CASE latest_ev.event_type
    WHEN 'scan_out' THEN 'Shipped' WHEN 'scan_in' THEN 'Returned'
    WHEN 'tested' THEN 'Tested' WHEN 'repair_open' THEN 'Repairing'
    WHEN 'repair_complete' THEN 'Repaired' ELSE 'Created' END AS status
FROM mli_barcodes b
JOIN mli_items i ON i.id = b.item_id
LEFT JOIN mli_sites s ON s.id = b.site_id
LEFT JOIN (
  SELECT itb.barcode_id, t.cost_per_unit
  FROM mli_item_transaction_barcodes itb
  JOIN mli_item_transactions t ON t.id = itb.item_transaction_id
  JOIN mli_barcodes b2 ON b2.id = itb.barcode_id
  WHERE b2.item_id = {item_id} AND t.cost_per_unit > 0
    AND itb.id = (
      SELECT MIN(itb2.id) FROM mli_item_transaction_barcodes itb2
      JOIN mli_item_transactions t2 ON t2.id = itb2.item_transaction_id
      WHERE itb2.barcode_id = itb.barcode_id AND t2.cost_per_unit > 0
    )
) base ON base.barcode_id = b.id
LEFT JOIN (
  SELECT ev.barcode_id, ev.event_type, ev.evt_time
  FROM (
    SELECT so.barcode_id, 'scan_out' AS event_type, so.created AS evt_time
      FROM mli_scan_outs so JOIN mli_barcodes b2 ON b2.id = so.barcode_id
      WHERE b2.item_id = {item_id} AND so.is_active = 1
    UNION ALL SELECT si.barcode_id, 'scan_in', si.created
      FROM mli_scan_ins si JOIN mli_barcodes b2 ON b2.id = si.barcode_id
      WHERE b2.item_id = {item_id} AND si.is_active = 1
    UNION ALL SELECT ti.barcode_id, 'tested', ti.created
      FROM mli_tested_items ti JOIN mli_barcodes b2 ON b2.id = ti.barcode_id
      WHERE b2.item_id = {item_id}
    UNION ALL SELECT ri.barcode_id, 'repair_open', ri.created
      FROM mli_repair_items ri JOIN mli_repairs r2 ON r2.id = ri.repair_id
      JOIN mli_barcodes b2 ON b2.id = ri.barcode_id
      WHERE b2.item_id = {item_id} AND r2.repair_completed = 0
    UNION ALL SELECT ri.barcode_id, 'repair_complete', COALESCE(r.repair_completed_date, r.modified)
      FROM mli_repair_items ri JOIN mli_repairs r ON r.id = ri.repair_id
      JOIN mli_barcodes b2 ON b2.id = ri.barcode_id
      WHERE b2.item_id = {item_id} AND r.repair_completed = 1
  ) ev
  WHERE (ev.barcode_id, ev.evt_time) IN (
    SELECT barcode_id, MAX(evt_time) FROM (
      SELECT so.barcode_id, so.created AS evt_time
        FROM mli_scan_outs so JOIN mli_barcodes b2 ON b2.id = so.barcode_id
        WHERE b2.item_id = {item_id} AND so.is_active = 1
      UNION ALL SELECT si.barcode_id, si.created
        FROM mli_scan_ins si JOIN mli_barcodes b2 ON b2.id = si.barcode_id
        WHERE b2.item_id = {item_id} AND si.is_active = 1
      UNION ALL SELECT ti.barcode_id, ti.created
        FROM mli_tested_items ti JOIN mli_barcodes b2 ON b2.id = ti.barcode_id
        WHERE b2.item_id = {item_id}
      UNION ALL SELECT ri.barcode_id, ri.created
        FROM mli_repair_items ri JOIN mli_repairs r2 ON r2.id = ri.repair_id
        JOIN mli_barcodes b2 ON b2.id = ri.barcode_id
        WHERE b2.item_id = {item_id} AND r2.repair_completed = 0
      UNION ALL SELECT ri.barcode_id, COALESCE(r.repair_completed_date, r.modified)
        FROM mli_repair_items ri JOIN mli_repairs r ON r.id = ri.repair_id
        JOIN mli_barcodes b2 ON b2.id = ri.barcode_id
        WHERE b2.item_id = {item_id} AND r.repair_completed = 1
    ) allev GROUP BY barcode_id
  )
) latest_ev ON latest_ev.barcode_id = b.id
LEFT JOIN (
  SELECT so.barcode_id, o.rental_contract_number, o.date_receive
  FROM mli_scan_outs so
  JOIN mli_orders o ON o.id = so.order_id
  JOIN mli_barcodes b2 ON b2.id = so.barcode_id
  WHERE b2.item_id = {item_id} AND so.is_active = 1
    AND so.created = (
      SELECT MAX(so3.created) FROM mli_scan_outs so3
      WHERE so3.barcode_id = so.barcode_id AND so3.is_active = 1
    )
) latest_order ON latest_order.barcode_id = b.id
WHERE b.item_id = {item_id} AND b.is_active = 1 AND b.id > {last_bc}
ORDER BY b.id
LIMIT 500;
