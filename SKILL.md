# Qianlima Sales Leads Extractor

**Description:** A custom OpenClaw skill to automate the extraction, splitting, and beautification of sales leads (Electronic Seals and Electronic Contracts) from the Qianlima (乙方宝) platform.

## Tool Execution
When the user asks you to extract sales leads from Qianlima or run the claw for seals/contracts, you must run the following python script using your terminal tool:
```bash
python claw_runner.py
```

## Handling Interactive Login (Crucial)
Qianlima requires users to scan a WeChat QR code to log in. This script checks for an active session. If the session is invalid, the script will output the following log:
`[ACTION_REQUIRED] 登录已失效或未登录，准备截图二维码...`
and it will save a QR code to `qrcode.png`.

**YOUR RESPONSIBILITY AS AN AGENT:**
1. Monitor the standard output of the python script.
2. If you see the interactive login warning, you MUST pause your terminal monitoring, copy `qrcode.png` into the user's view (or embed it in a markdown message/artifact), and tell the user: "Please scan the QR code to login."
3. Once the user replies that they have scanned the QR code (e.g. "已扫码", "done", "scanned"), you MUST create a signal file to resume the python script. Run the following command in another terminal or standard execution:
```bash
touch login_success.txt
```
4. The python script will automatically consume this file, delete it, and proceed with the extraction.

## Outputs
The script automatically cleans the data (top 30), splits it by geographical regions (North China, East China, South China), and generates three heavily formatted and beautified Excel files:
- `销售线索_华北.xlsx`
- `销售线索_华东.xlsx`
- `销售线索_华南.xlsx`

Once the script finishes execution, notify the user that the formatted excel files are ready in the skill's working directory.
