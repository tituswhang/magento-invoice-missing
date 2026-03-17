-- NOTE: Replace <your_database> with your Magento database name if tables are in a
-- different schema than the current connection's default database.
SELECT so.increment_id, so.created_at, sop.cc_type
FROM sales_order so
     INNER JOIN sales_order_payment sop ON so.entity_id = sop.parent_id
     INNER JOIN sales_order_item soi ON so.entity_id = soi.order_id AND ifnull(soi.qty_canceled, 0) + ifnull(soi.qty_refunded, 0) = 0
     INNER JOIN lg_sales_order_item lsoi ON soi.item_id = lsoi.item_id AND lsoi.erp_product_type IN ('omd', 'omv')
     LEFT JOIN lg_gerp_sales_order_item lgsoi ON soi.item_id = lgsoi.item_id
     LEFT JOIN sales_invoice_item sii ON soi.item_id = sii.order_item_id
     LEFT JOIN sales_invoice si ON sii.parent_id = si.entity_id
WHERE so.store_id IN (2, 7, 13) -- adjust store_ids to match your environment (e.g. 2=OBS, 7=EOS, 13=PM)
  AND so.created_at BETWEEN '2025-01-01' AND DATE_SUB(NOW(), INTERVAL 4 DAY)
  AND so.status NOT IN ('canceled', 'closed')
  AND si.entity_id IS NULL
  AND lgsoi.line_status_code NOT IN ('CANCELLED')
  -- Exclude already-handled orders (add resolved increment_ids here as the list grows):
  AND so.increment_id NOT IN (
    -- '1234567890',
    -- '1234567891'
  )
GROUP BY so.increment_id, so.created_at, sop.cc_type
ORDER BY so.created_at;
