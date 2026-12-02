# SkyInvest — Minecraft 26.2 (Fabric)

Client-side Hypixel SkyBlock investment bookkeeping.

## Current implementation

- Fabric client scaffold targeting Minecraft 26.2 / Java 25.
- F8 captures the item currently hovered in a container screen.
- Captures are stored locally in `config/skyinvest/events.jsonl`.
- Optional Google Apps Script sync stores F8 captures in a `Captures` tab.
- The Apps Script backend now supports confirmed BUY/SELL ledger transactions, order snapshots, and weighted-average P/L calculations.

## Accounting and data model

The spreadsheet contains four tabs:

| Tab | Purpose |
| --- | --- |
| `Captures` | F8 observations only. These do not affect holdings or P/L. |
| `Transactions` | Confirmed BUY and SELL records. |
| `Orders` | Manually confirmed Buy Order / Sell Offer snapshots and status. |
| `Positions` | Rebuilt holdings, average cost, remaining cost basis, realised P/L and optional Bazaar liquidation estimate. |

The ledger uses moving weighted-average cost basis. Buy fees are added to inventory cost. Sell fees reduce net proceeds. Realised P/L is calculated when a SELL transaction is recorded. The Apps Script menu **SkyInvest → Refresh Bazaar prices** fetches Hypixel's public Bazaar snapshot and estimates liquidation value using the weighted average of active buy orders (`quick_status.buyPrice`). Unrealised P/L is shown before any further selling fees and is only an estimate; it is blank for items that do not match a Bazaar product ID. The official API documents this as an aggregate market summary, not a personal order feed (<https://api.hypixel.net/>).

### Manual transaction request format

Send a JSON POST to the Apps Script endpoint. The `sharedSecret` must match the Apps Script Script Property.

BUY example:

```json
{
  "sharedSecret": "YOUR_SECRET",
  "eventId": "unique-event-id",
  "eventType": "TRANSACTION",
  "transactionType": "BUY",
  "timestamp": "2026-12-02T10:00:00Z",
  "itemName": "Enchanted Diamond",
  "itemId": "ENCHANTED_DIAMOND",
  "quantity": 128,
  "unitPrice": 1200,
  "fee": 0,
  "source": "MANUAL",
  "notes": "Claimed from Bazaar order"
}
```

SELL uses the same fields with `transactionType: "SELL"`. Quantity and unitPrice are required; fee defaults to zero. A sale larger than the recorded position is flagged for review and is not allowed to create negative holdings.

### Manual order snapshot request format

```json
{
  "sharedSecret": "YOUR_SECRET",
  "eventId": "unique-snapshot-event-id",
  "eventType": "ORDER_UPSERT",
  "orderId": "local-order-reference-001",
  "side": "BUY",
  "itemName": "Enchanted Diamond",
  "itemId": "ENCHANTED_DIAMOND",
  "limitPrice": 1100,
  "targetQuantity": 1000,
  "filledQuantity": 250,
  "status": "PARTIALLY_FILLED",
  "source": "MANUAL_CONFIRMATION"
}
```

Allowed order statuses: `OPEN`, `PARTIALLY_FILLED`, `FILLED`, `CANCELLED`, `EXPIRED`, `UNKNOWN`.

Order snapshots are not automatically converted to transactions. Record the actual filled/claimed quantity as a BUY transaction when it is confirmed, and record a SELL transaction when the sale completes. This avoids counting unfilled orders as owned items. Use **SkyInvest → Rebuild positions** to recalculate the ledger after spreadsheet corrections.

## Important limits

- F8 captures the hovered stack only; it cannot safely infer the actual Bazaar order quantity or price.
- The public Hypixel Bazaar API exposes market aggregates, not your personal order list or fill history. It can provide a rough current liquidation estimate, but cannot confirm your personal order fills.
- Order status and filled quantities must currently be confirmed manually.
- The mod does not place orders, collect items, click GUI controls, or automate gameplay.
- This is bookkeeping software, not tax or financial reporting software.

## Build

Requirements: JDK 25 and Gradle 9.7.1 (or a Gradle wrapper).

```bash
gradle build
```

Output JAR: `build/libs/skyinvest-0.1.0.jar`.

## Install

1. Build the project.
2. Copy the JAR into the Minecraft 26.2 Fabric `mods` folder.
3. Start Minecraft, open an inventory/Bazaar container, hover an item and press F8.
4. Captures are stored locally and optionally synced to Google Sheets.

## Google Sheets setup

1. Open your Google Sheet and choose **Extensions → Apps Script**.
2. Replace the script with `apps-script/Code.gs`.
3. In **Project Settings → Script Properties**, add `SKYINVEST_SHARED_SECRET` with a long random value.
4. Run `setupSkyInvestSheet` once and approve the spreadsheet permission.
5. Deploy as a Web App, execute as your account, and select an access setting appropriate to your security needs.
6. Copy the deployed `/exec` URL.
7. After running the mod once, edit `config/skyinvest/settings.properties`:

```properties
web_app_url=https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec
shared_secret=THE_SAME_SECRET
```

8. Restart Minecraft. F8 captures will sync to the `Captures` tab.

Do not share the web-app URL and secret together. Rotate the secret if exposed.

## Compatibility status

The source is a development scaffold and has not yet been compiled or tested against your exact Minecraft/Fabric client. If Gradle reports an error, provide the full error output and your installed Fabric Loader/API versions.
