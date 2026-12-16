# 給 AI 的說明（Claude Code 讀這份；內容同 AGENTS.md）

這個 repo 收錄空軍軍官學校學生班長的例行業務。每個業務一個資料夾，放在 `skills/` 底下；資料夾裡的 `SKILL.md` 是那項業務的完整做法。

使用者提出下面的要求時，先讀對應的 `SKILL.md`，照裡面的流程做，不要自己另想做法。`SKILL.md` 裡寫的 `scripts/`、`references/`、`assets/` 都在那個技能資料夾底下。

| 使用者說的 | 讀這份 |
|---|---|
| 打今天的中獎、打中獎、貼上督檢缺失通知、某人嘉許／糾正／加點／扣點／提早假、名冊刪人或改字 | `skills/zhongjiang-roster/SKILL.md` |

## 所有業務共通的規則

- 需要 Windows、桌面版 Excel、有 openpyxl 的 Python，而且你要能在使用者電腦上執行 Python 和 PowerShell。少了任何一樣，先告訴使用者缺什麼，不要改用別的方式產生 Excel。
- 第一次使用時，技能的 `references/facts.md` 會有「（待填）」。照同資料夾的 `setup.md` 向使用者收齊初始資訊，再開始工作。
- 名單、寢室表和名冊都有個資。不要把它們上傳到網路或貼到公開的地方。填好的 `facts.md` 也有人名：不要 commit 或 push，使用者要推 repo 時先提醒他。
- 文件會交給長官批示。查不到的人名、寢室、款次和點數一律問使用者，不要猜。
- 使用者給了新的寫法或更正時，更新該技能的 `references/facts.md`，下次照新的做。
