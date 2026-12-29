# Client brief (fictional)

> Written for this demonstration, using needs that came up in public freelance listings. Juniper Lane Home is not a real client.

**Business:** Juniper Lane Home, an online homeware shop. It sells 24 products through its own web store and a marketplace.

**Request**

"Sales are well up on last year, but profit has barely moved. I can see revenue by product. I can't see which products still make money after fees, shipping, refunds and ads."

**What they need**

1. Profit by product after every cost that belongs to it.
2. A clear list of products that lose money, and why.
3. A comparison of the two sales channels.
4. This year against the same months last year.
5. A short summary with three recommendations.

**What they supply (CSV exports, January 2025 to November 2026)**

- Order lines, order charges (channel fees and shipping), refunds, monthly ad spend.
- Product list and product costs, including the dates when costs changed.

**Known problems in the files**

- Order lines repeated when an export was run twice.
- Channel names and product codes typed in different ways, and two date formats.
- Product codes that are not in the product list.
- Fees and shipping are charged per order, not per product.

**Out of scope:** rent, salaries, tax and other overheads. "Profit" here means profit after ads, before overheads.

**Done when:** the dashboard totals agree with the source records, every row left out is explained, and new files can be loaded by re-running one script.
