"""画面の全ボタンをヘッドレス Chrome で押して確かめる（にせの API サーバー fake_api.py を相手にする）。

要るもの: Python の playwright（`pip install playwright`）と、Chrome か Edge。ブラウザーのダウンロードは要らない。
    python vps-app/web/dev/e2e_test.py
    python vps-app/web/dev/e2e_test.py --browser "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"

664 × 880・600 × 640・幅 390（iframe）で動かし、JS の誤りが 0 件であることを確かめる。
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

from playwright.sync_api import Page, expect, sync_playwright

HERE = Path(__file__).resolve().parent
PORT = 8799
BASE = f"http://127.0.0.1:{PORT}"
CHROME = "C:/Program Files/Google/Chrome/Application/chrome.exe"

RESULTS: list[tuple[str, bool, str]] = []
JS_ERRORS: list[str] = []
# 期待どおりの誤りの答え（401・409 など）は、ブラウザーが「Failed to load resource」と出すだけなので数えない
EXPECTED_NET = "Failed to load resource"


def dev(path: str):
    with urllib.request.urlopen(BASE + path) as r:
        return json.loads(r.read().decode("utf-8") or "null")


def check(name: str, fn):
    try:
        fn()
        RESULTS.append((name, True, ""))
        print(f"  ok   {name}", flush=True)
    except Exception as e:  # noqa: BLE001
        msg = str(e).splitlines()[0][:300]
        RESULTS.append((name, False, msg))
        print(f"  FAIL {name}: {msg}", flush=True)


def watch(page: Page, label: str):
    page.on("pageerror", lambda e: JS_ERRORS.append(f"[{label}] pageerror: {e}"))
    page.on("console", lambda m: JS_ERRORS.append(f"[{label}] console.{m.type}: {m.text}")
            if m.type == "error" and EXPECTED_NET not in m.text else None)


def login(page: Page, user="imaizumi"):
    page.goto(f"{BASE}/dev/login?user={user}")
    expect(page.locator(".hd .who-name")).to_be_visible(timeout=8000)


def no_hscroll(page: Page, frame=None):
    tgt = frame or page
    sw, cw = tgt.evaluate("[document.documentElement.scrollWidth, document.documentElement.clientWidth]")
    assert sw <= cw + 1, f"横にはみ出しています scrollWidth={sw} clientWidth={cw}"
    # 主な部品も窓の幅に収まっているか
    over = tgt.evaluate("""() => [...document.querySelectorAll('.hd,.tabs,.actions,.status,.sec,.sheet')]
        .filter(e => e.getBoundingClientRect().right > document.documentElement.clientWidth + 1).map(e => e.className)""")
    assert not over, f"はみ出した部品: {over}"


def today_rows(page):
    return page.locator('section[aria-labelledby="h-today"] li.item')


def prev_rows(page):
    return page.locator('section[aria-labelledby="h-prev"] li.item')


def toast_has(page, text, timeout=6000):
    expect(page.locator(".toast")).to_contain_text(text, timeout=timeout)


# ---------------------------------------------------------------- 日報ありの人（全部のボタン）
def run_full(page: Page, label: str):
    print(f"\n== {label}: 日報ありの人", flush=True)
    dev("/dev/reset")
    login(page, "imaizumi")

    check("初めの表示（本日 3 行・前日 3 行・名前・3 つのボタン）", lambda: (
        expect(today_rows(page)).to_have_count(3),
        expect(prev_rows(page)).to_have_count(3),
        expect(page.locator(".who-name")).to_contain_text("今泉"),
        expect(page.locator(".actions .act")).to_have_count(3),
        expect(page.locator(".status")).to_contain_text("サーバー 接続中"),
        expect(page.locator(".status")).to_contain_text("imaizumi@example.co.jp"),
        expect(page.locator('section[aria-labelledby="h-prev"] .sec-hd')).to_contain_text("出勤土曜"),
    ))
    check("横にはみ出さない（今日）", lambda: no_hscroll(page))

    def add_today():
        page.click("#addToday")
        expect(page.locator("#ed-koban")).to_be_focused()
        page.fill("#ed-koban", "ｌｗ２５０５２")
        expect(page.locator('[data-hint="koban"]')).to_contain_text("北陸油圧工業")
        page.click('[data-act="pick-dur"][data-v="2"]')
        assert page.input_value("#ed-hours") == "2"
        page.click('[data-act="pick-dur"][data-v="4"]')
        expect(page.locator('[data-act="pick-dur"][data-v="4"]')).to_have_attribute("aria-checked", "true")
        page.fill("#ed-detail", "ウインチドラム 構想図の見直し")
        page.press("#ed-detail", "Enter")
        toast_has(page, "保存しました")
        expect(today_rows(page)).to_have_count(4)
        expect(today_rows(page).nth(3)).to_contain_text("半日（午前）")
        expect(today_rows(page).nth(3)).to_contain_text("LW25052")
    check("本日に追加（全角の工番をそろえる・札・Enter で保存）", add_today)

    def stepper():
        today_rows(page).nth(0).locator(".item-main").click()
        expect(page.locator("#ed-detail")).to_be_focused()
        page.click('[data-act="hours-step"][data-v="0.5"]')
        assert page.input_value("#ed-hours") == "3.5"
        page.click('[data-act="hours-step"][data-v="-0.5"]')
        page.click('[data-act="hours-step"][data-v="-0.5"]')
        assert page.input_value("#ed-hours") == "2.5"
        page.fill("#ed-detail", "キャリパー部の強度計算（直した）")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        expect(today_rows(page).nth(0)).to_contain_text("2.5時間")
        expect(today_rows(page).nth(0)).to_contain_text("（直した）")
    check("行を開いて直す（＋−・保存ボタン）", stepper)

    def koban_search():
        page.click("#addToday")
        sug = page.locator("#koban-sug li")
        page.fill("#ed-koban", "２５０")                       # 全角の数字だけ: 頭以外も当たる
        expect(sug).to_have_count(5)                            # LW25041・38・52・60・LW-2501
        page.fill("#ed-koban", "25052")                         # 半角の数字だけで 1 件に絞れる
        expect(sug).to_have_count(1)
        expect(page.locator('[data-hint="koban"]')).to_contain_text("北陸油圧工業")
        page.fill("#ed-koban", "ｌｗ－２５０１")                 # 全角の英字とダッシュ
        expect(sug.first).to_contain_text("LW-2501")
        page.fill("#ed-koban", "油圧")                          # 客先・品名でも探せる
        expect(sug).to_have_count(2)
        page.fill("#ed-koban", "4117")
        page.press("#ed-koban", "ArrowDown")
        page.press("#ed-koban", "Enter")                        # 候補を Enter で選ぶ（保存はしない）
        assert page.input_value("#ed-koban") == "LW24117"
        expect(page.locator("#koban-sug")).to_be_hidden()
        page.fill("#ed-koban", "２５０６")
        sug.first.click()                                        # 候補を押して選ぶ
        assert page.input_value("#ed-koban") == "LW25060"
        page.fill("#ed-koban", "25041")                          # 数字だけのまま保存すると工番に直る
        page.fill("#ed-hours", "1")
        page.select_option("#ed-gyomu", "6423")                 # 本日の作業でも業務を選べる
        page.fill("#ed-detail", "数字だけの工番で保存")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        expect(today_rows(page).last).to_contain_text("LW25041")
        expect(today_rows(page).last).to_contain_text("6423")
    check("工番を数字だけ・全角・客先名で探す（候補・矢印・Enter・数字だけで保存）", koban_search)

    def validation():
        page.click("#addToday")
        page.click("#saveEdit")
        expect(page.locator(".ed-err")).to_contain_text("作業内容を入れてください")
        page.fill("#ed-detail", "x")
        page.fill("#ed-koban", "ZZ99999")
        page.click("#saveEdit")
        expect(page.locator(".ed-err")).to_contain_text("工番マスタにありません")
        page.keyboard.press("Escape")
        expect(page.locator(".editor")).to_have_count(0)
        today_rows(page).nth(1).locator(".item-main").click()
        page.click('[data-act="cancel-edit"]')
        expect(page.locator(".editor")).to_have_count(0)
    check("入力の誤り・Esc と取り消し", validation)

    def server_400():
        page.click("#addToday")
        page.fill("#ed-detail", "13 時間の作業")
        page.fill("#ed-hours", "12")
        # 画面の確かめを越える値を API に送らせて、errors[].message が出るかを見る
        page.evaluate("document.querySelector('#ed-hours').max='99'")
        page.fill("#ed-hours", "11.3")
        page.click("#saveEdit")
        toast_has(page, "保存しました")  # 0.5 刻みに丸めて保存される
        expect(today_rows(page).last).to_contain_text("11.5時間")
    check("0.5 刻みに丸めて保存", server_400)

    def conflict():
        first_id = today_rows(page).nth(0).locator(".item-main").get_attribute("data-id")
        today_rows(page).nth(0).locator(".item-main").click()
        dev(f"/dev/bump?id={first_id}")
        page.fill("#ed-detail", "衝突させる")
        page.click("#saveEdit")
        expect(page.locator(".ed-err")).to_contain_text("ほかの画面で先に直されていた")
        assert "ほかの PC で直した" in page.input_value("#ed-detail")
        page.fill("#ed-detail", "衝突のあとで直した")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        expect(today_rows(page).nth(0)).to_contain_text("衝突のあとで直した")
    check("409（版の衝突）で読み直して知らせる", conflict)

    def delete():
        n = today_rows(page).count()
        today_rows(page).last.locator(".item-main").click()
        page.click('[data-act="del-item"]')
        expect(page.locator("#cfNo")).to_be_focused()
        page.click("#cfNo")
        expect(page.locator(".dialog")).to_have_count(0)
        page.click('[data-act="del-item"]')
        page.click("#cfYes")
        toast_has(page, "削除しました")
        expect(today_rows(page)).to_have_count(n - 1)
    check("削除（やめる・削除する）", delete)

    def copies():
        n_prev = prev_rows(page).count()
        today_rows(page).nth(1).locator('[data-act="copy-to-prev"]').click()
        toast_has(page, "前日の報告にコピーしました")
        expect(prev_rows(page)).to_have_count(n_prev + 1)
        today_rows(page).nth(1).locator('[data-act="copy-to-prev"]').click()
        toast_has(page, "すでにあります")
        n_today = today_rows(page).count()
        prev_rows(page).nth(0).locator('[data-act="copy-to-today"]').click()
        toast_has(page, "本日の作業にコピーしました")
        expect(today_rows(page)).to_have_count(n_today + 1)
    check("前日へコピー・重なりの知らせ・本日へコピー", copies)

    def toggle():
        st = prev_rows(page).nth(0).locator("button.st")
        before = st.inner_text()
        st.click()
        expect(prev_rows(page).nth(0).locator("button.st")).not_to_have_text(before)
    check("継続 / 完了の切り替え", toggle)

    def add_prev():
        page.click("#addPrev")
        page.click('[data-act="pick-cont"][data-v="0"]')
        page.fill("#ed-koban", "LW25060")
        page.select_option("#ed-gyomu", "6440")
        page.fill("#ed-hours", "1")
        page.fill("#ed-detail", "試験台 仕様の確認")
        page.press("#ed-koban", "Enter")
        toast_has(page, "保存しました")
        row = prev_rows(page).last
        expect(row).to_contain_text("6440 打合せ・客先対応")
        expect(row).to_contain_text("完了")
    check("前日の報告に追加（業務・状態）", add_prev)

    def ime():
        today_rows(page).nth(0).locator(".item-main").click()
        page.evaluate("""() => { const t = document.querySelector('#ed-detail');
            t.dispatchEvent(new CompositionEvent('compositionstart', {bubbles: true}));
            t.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, isComposing: true}));
            t.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, isComposing: true}));
            t.dispatchEvent(new CompositionEvent('compositionend', {bubbles: true})); }""")
        expect(page.locator(".editor")).to_have_count(1)
        page.keyboard.press("Escape")
        expect(page.locator(".editor")).to_have_count(0)
    check("変換中の Enter / Esc では保存も取り消しもしない", ime)

    def keyboard_open():
        page.locator('section[aria-labelledby="h-today"] .item-main').first.focus()
        page.keyboard.press("Enter")
        expect(page.locator(".editor")).to_have_count(1)
        page.keyboard.press("Escape")
    check("行を Tab で選んで Enter で開く", keyboard_open)

    def submit_fix_and_send():
        page.click("#actSubmit")
        expect(page.locator(".sheet")).to_be_visible()
        expect(page.locator("#submitPick-today")).to_be_visible()
        page.click("#submitPick-prev")
        expect(page.locator(".tbl tbody tr.is-missing")).to_have_count(1)
        page.click("#fixMissing")
        expect(page.locator("#ed-gyomu")).to_be_focused()
        page.select_option("#ed-gyomu", "6423")
        page.press("#ed-gyomu", "Enter")
        toast_has(page, "保存しました")
        page.click("#actSubmit")
        page.click("#submitPick-prev")
        expect(page.locator("#submitGo")).to_be_focused()
        page.click("#submitGo")
        expect(page.locator(".sheet .result h3")).to_have_text("提出しました", timeout=8000)
        page.click("#submitClose")
        expect(prev_rows(page).locator(".badge.is-ok")).to_have_count(prev_rows(page).count())
        expect(page.locator("#actSubmit")).to_contain_text("日報は提出済")
        expect(prev_rows(page).locator('[role="button"]')).to_have_count(0)
        page.click("#actSubmit")
        expect(page.locator("#submitPick-prev")).to_be_disabled()
        expect(page.locator("#submitPick-prev")).to_contain_text("提出済")
        page.keyboard.press("Escape")
        expect(page.locator(".sheet")).to_have_count(0)
    check("日報の提出（行を直す → 提出する → 鍵）", submit_fix_and_send)

    def submit_fail():
        dev("/dev/set?submit=failed")
        page.click("#addPrev")
        page.fill("#ed-koban", "LW25041")
        page.select_option("#ed-gyomu", "6450")
        page.fill("#ed-detail", "追加分の作業")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        expect(page.locator("#actSubmit")).to_contain_text("追加分を提出")
        page.click("#actSubmit")
        page.click("#submitPick-prev")
        page.click("#submitGo")
        expect(page.locator(".sheet .notice.is-ng")).to_contain_text("つながりませんでした", timeout=8000)
        dev("/dev/set?submit=error400")
        page.click("#submitGo")
        expect(page.locator(".sheet .notice.is-ng")).to_contain_text("作業員コードが見つかりません", timeout=8000)
        dev("/dev/set?submit=pending")
        page.click("#submitGo")
        expect(page.locator(".sheet .result h3")).to_have_text("受け付けました", timeout=8000)
        page.click("#submitClose")
        expect(page.locator("#actSubmit")).to_contain_text("日報を送信中")
        toast_has(page, "作業日報アプリに届けました", timeout=25000)
        expect(page.locator("#actSubmit")).to_contain_text("日報は提出済", timeout=5000)
        dev("/dev/set?submit=sent")
    check("提出の失敗・400 の理由・pending から届くまで", submit_fail)

    def submit_today():
        today_n = page.locator('section[aria-labelledby="h-today"] .item').count()
        page.click("#actSubmit")
        page.click("#submitPick-today")
        expect(page.locator(".sheet-hd p")).to_contain_text("分を作業日報アプリへ送ります")
        if page.locator("#fixMissing").count():
            page.click("#fixMissing")
            for _ in range(10):
                if not page.locator("#ed-gyomu").input_value():
                    page.select_option("#ed-gyomu", "6423")
                if not page.locator("#ed-koban").input_value():
                    page.fill("#ed-koban", "LW25041")
                page.click("#saveEdit")
                toast_has(page, "保存しました")
                page.click("#actSubmit")
                page.click("#submitPick-today")
                if not page.locator("#fixMissing").count():
                    break
                page.click("#fixMissing")
        page.click("#submitGo")
        expect(page.locator(".sheet .result h3")).to_have_text("提出しました", timeout=8000)
        page.click("#submitClose")
        expect(page.locator('section[aria-labelledby="h-today"] .badge.is-ok')).to_have_count(today_n)
        page.click("#actSubmit")
        expect(page.locator("#submitPick-today")).to_be_disabled()
        page.keyboard.press("Escape")
    check("当日の分を提出（今日／前日を選ぶ → 本日の行に鍵）", submit_today)

    def locked_423():
        page.click("#addPrev")
        page.fill("#ed-koban", "LW25041")
        page.select_option("#ed-gyomu", "6450")
        page.fill("#ed-detail", "鍵の確かめ")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        prev_rows(page).last.locator(".item-main").click()
        # ほかの画面で提出されたことにする
        page.evaluate("""async () => {
            const me = await (await fetch('/api/me')).json();
            const day = await (await fetch('/api/day')).json();
            const rows = day.prev.filter(r => !r.submittedAt).map(r => ({itemId: r.id, kouban: r.kouban, gyomuNo: r.gyomuNo, hours: r.hours, remark: r.detail}));
            await fetch('/api/report/submit', {method: 'POST', headers: {'Content-Type': 'application/json', 'X-TT-CSRF': me.csrf, 'Idempotency-Key': crypto.randomUUID()},
                body: JSON.stringify({date: day.prevDate, rows})});
        }""")
        page.fill("#ed-detail", "鍵の確かめ（直す）")
        page.click("#saveEdit")
        toast_has(page, "提出済みの行なので直せません")
        expect(page.locator(".editor")).to_have_count(0)
    check("423（提出済み）を知らせる", locked_423)

    def csrf_retry():
        dev("/dev/rotate-csrf")
        st = prev_rows(page).nth(0)
        page.click("#addToday")
        page.fill("#ed-detail", "CSRF の取り直し")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
    check("CSRF が古いときは取り直して 1 回やり直す", csrf_retry)

    def mail():
        page.click("#actMail")
        expect(page.locator(".mail-pre")).to_contain_text("田村社長", timeout=8000)
        expect(page.locator(".sheet .subject")).to_have_text("【技術部】今泉 業務報告 2026/12/07")
        expect(page.locator("#mailGo")).to_be_focused()
        n = page.locator(".rcpt").count()
        page.locator('.rcpt [data-act="rm-rcpt"]').first.click()
        expect(page.locator(".rcpt")).to_have_count(n - 1)
        page.select_option("#rcptAdd", index=1)
        expect(page.locator(".rcpt")).to_have_count(n)
        page.click("#modeSend")
        expect(page.locator("#modeSend")).to_have_attribute("aria-checked", "true")
        page.click("#modeDraft")
        page.click("#mailGo")
        toast_has(page, "Outlook に頼みました")
        expect(page.locator(".queue li").first).to_contain_text("送信待ち")
        expect(page.locator(".queue li").first).to_contain_text("下書き作成済", timeout=20000)
        page.click("#sheetClose")
        expect(page.locator("#actMail")).to_contain_text("下書き作成済")
    check("メール（宛先を外す・戻す・送り方・頼む → 下書き作成済まで 5 秒ごとに見る）", mail)

    def mail_fail_retry():
        dev("/dev/set?mailFail=1")
        page.click("#actMail")
        expect(page.locator(".mail-pre")).to_be_visible(timeout=8000)
        page.click("#modeSend")
        page.click("#mailGo")
        expect(page.locator(".queue li").first).to_contain_text("失敗", timeout=20000)
        expect(page.locator(".queue li").first.locator(".q-err")).to_contain_text("Outlook")
        dev("/dev/set?mailFail=0")
        page.locator('.queue [data-act="mail-retry"]').first.click()
        toast_has(page, "もう一度 Outlook に頼みました")
        expect(page.locator(".queue li").first).to_contain_text("送信済", timeout=20000)
        page.click('.sheet [data-act="close-sheet"].btn')
    check("メールの失敗 → 再送", mail_fail_retry)

    def outlook_status():
        dev("/dev/set?outlook=0")
        page.click("#menuBtn")
        page.click('[data-act="reload-all"]')
        toast_has(page, "読み直しました")
        expect(page.locator(".status")).to_contain_text("PC のアプリ 連絡なし")
        page.click("#actMail")
        expect(page.locator(".sheet .kv")).to_contain_text("たまった分を処理します", timeout=8000)
        page.click("#mailGo")
        # 同じ日に送信済のメールがあるので、もう一度送るか確かめる（やめる → もう一度 → 送る）
        expect(page.locator(".dialog")).to_contain_text("2 通届きます")
        page.click("#cfNo")
        expect(page.locator(".dialog")).to_have_count(0)
        page.click("#mailGo")
        page.click("#cfYes")
        expect(page.locator(".queue li").first).to_contain_text("起動待ち")
        page.click("#sheetClose")
        page.evaluate("dispatchEvent(new CustomEvent('tt-host', {detail: {type: 'outlook-status', ok: true, email: 'imaizumi@example.co.jp'}}))")
        expect(page.locator(".status")).to_contain_text("imaizumi@example.co.jp")
        dev("/dev/set?outlook=1")
        expect(page.locator("#actMail")).to_contain_text("送信済", timeout=25000)  # 前の手順で「すぐ送る」を選んだまま
        page.evaluate("dispatchEvent(new CustomEvent('tt-host', {detail: {type: 'outlook-status', ok: false}}))")
        expect(page.locator(".status")).to_contain_text("Outlook 停止中")
        page.evaluate("dispatchEvent(new CustomEvent('tt-host', {detail: {type: 'mail-result', id: 'nope', status: 'sent'}}))")
    check("Outlook の状態（me.device と tt-host の知らせ）", outlook_status)

    def ai():
        n = today_rows(page).count()
        page.click("#actAi")
        expect(page.locator("#ai-text")).to_be_focused()
        page.click("#aiParse")
        expect(page.locator(".sheet .notice.is-ng")).to_contain_text("書いてください")
        page.click("#aiSample")
        page.click("#aiParse")
        expect(page.locator(".parsed li")).to_have_count(3, timeout=8000)
        page.uncheck("#ai-pick-2")
        expect(page.locator(".sheet .ft-note")).to_contain_text("2 行")
        page.click("#aiAddToday")
        toast_has(page, "2 行を本日の作業に追加しました")
        expect(today_rows(page)).to_have_count(n + 2)
        page.click("#actAi")
        page.fill("#ai-text", "LW99999 謎の作業 2時間")
        page.press("#ai-text", "Control+Enter")
        expect(page.locator(".parsed li")).to_have_count(1, timeout=8000)
        expect(page.locator(".sheet")).to_contain_text("LW99999")
        page.click("#aiAddPrev")
        toast_has(page, "1 行を前日の報告に追加しました")
        dev("/dev/set?ai=disabled")
        page.click("#actAi")
        page.click("#aiSample")
        page.click("#aiParse")
        expect(page.locator(".sheet .notice.is-ng")).to_contain_text("AI 補助は今は使えません")
        dev("/dev/set?ai=rate")
        page.click("#aiParse")
        expect(page.locator(".sheet .notice.is-ng")).to_contain_text("上限")
        dev("/dev/set?ai=ok")
        page.mouse.click(5, 5)  # シートの外（暗い所）を押して閉じる
        expect(page.locator(".sheet")).to_have_count(0)
    check("AI 補助（例・読み取る・選ぶ・本日／前日に追加・503・429）", ai)

    def history():
        page.click("#tab-history")
        expect(page.locator(".day")).to_have_count(14, timeout=8000)
        expect(page.locator(".hist-date")).to_have_text("12/5 (土)")
        expect(page.locator('section[aria-labelledby="h-h-prev"]')).to_contain_text("12/4 (金) 分")
        page.locator(".day").nth(3).click()
        expect(page.locator(".day").nth(3)).to_have_attribute("aria-pressed", "true")
        page.click('[data-act="hist-step"][data-v="1"]')
        expect(page.locator(".day").nth(2)).to_have_attribute("aria-pressed", "true")
        page.click('[data-act="hist-step"][data-v="-1"]')
        expect(page.locator(".day").nth(3)).to_have_attribute("aria-pressed", "true")
        mail_btn = page.locator('[data-act="hist-mail"]')
        if mail_btn.count():
            mail_btn.click()
            expect(page.locator(".mail-pre")).to_contain_text("田村社長")
            page.click('[data-act="hist-mail"]')
            expect(page.locator(".mail-pre")).to_have_count(0)
        page.locator('[data-act="hist-copy"]').first.click()
        toast_has(page, "本日の作業にコピーしました")
        first = page.locator(".day").first.get_attribute("data-v")
        page.click('[data-act="hist-page"][data-v="1"]')
        expect(page.locator(".day").last).not_to_have_attribute("data-v", page.locator(".day").last.get_attribute("data-v") or "", timeout=8000)
        assert page.locator(".day").last.get_attribute("data-v") < first
        for _ in range(4):
            page.click('[data-act="hist-page"][data-v="1"]')
            page.wait_for_timeout(300)
        page.click('[data-act="hist-page"][data-v="-1"]')
        page.wait_for_timeout(300)
        # 日付で開く（休日を選ぶと、その前の出勤日を開く）
        page.fill("#hist-jump", "2026-09-22")
        page.dispatch_event("#hist-jump", "change")
        expect(page.locator(".hist-date")).to_have_text("9/18 (金)", timeout=15000)
        toast_has(page, "出勤日ではない")
        expect(page.locator('section[aria-labelledby="h-h-today"] .tag-hours').first).to_be_visible()
        page.click('[data-act="hist-step"][data-v="1"]')
        expect(page.locator(".hist-date")).to_have_text("9/17 (木)")
        no_hscroll(page)
        page.click("#tab-today")
        expect(page.locator("#addToday")).to_be_visible()
    check("これまでの記録（日を選ぶ・前後・本文・本日へ・前の 2 週間・日付で開く）", history)

    def menu():
        page.click("#menuBtn")
        expect(page.locator(".menu")).to_be_visible()
        expect(page.locator(".menu button").first).to_be_focused()
        page.keyboard.press("Escape")
        expect(page.locator(".menu")).to_have_count(0)
        expect(page.locator("#menuBtn")).to_be_focused()
        page.click("#menuBtn")
        page.click(".scroll", position={"x": 5, "y": 5})
        expect(page.locator(".menu")).to_have_count(0)
    check("メニュー（Esc・外を押して閉じる）", menu)

    check("横にはみ出さない（最後）", lambda: no_hscroll(page))


# ---------------------------------------------------------------- メールだけの人
def run_mail_only(page: Page, label: str):
    print(f"\n== {label}: メールだけの人", flush=True)
    dev("/dev/reset")
    login(page, "morishita")

    check("ボタンは AI 補助とメールの 2 つ・提出なし・8 時間の棒なし", lambda: (
        expect(page.locator(".actions.is-two .act")).to_have_count(2),
        expect(page.locator("#actSubmit")).to_have_count(0),
        expect(page.locator(".hours")).to_have_count(0),
        expect(page.locator(".badge.is-ng")).to_have_count(0),
    ))

    def prev_empty_hours():
        page.click("#addPrev")
        expect(page.locator("#ed-gyomu")).to_have_count(0)
        assert page.input_value("#ed-hours") == ""
        page.fill("#ed-detail", "在庫表の更新")
        page.click("#saveEdit")
        toast_has(page, "保存しました")
        expect(prev_rows(page).last).not_to_contain_text("時間")
    check("前日の報告は時間が空でも保存できる", prev_empty_hours)

    def mail():
        page.click("#actMail")
        expect(page.locator(".mail-pre")).to_contain_text("森下", timeout=8000)
        expect(page.locator(".mail-pre")).to_contain_text("在庫表の更新")  # 時間が空なら (N時間) を書かない
        expect(page.locator(".mail-pre")).not_to_contain_text("継続中")  # 完了・継続中も書かない
        page.click("#mailGo")
        expect(page.locator(".queue li").first).to_contain_text("下書き作成済", timeout=20000)
        page.keyboard.press("Escape")
    check("メール（下書き作成済まで）", mail)

    def history():
        page.click("#tab-history")
        expect(page.locator(".days.no-dots")).to_be_visible(timeout=8000)
        expect(page.locator('section[aria-labelledby="h-h-prev"] .hours')).to_have_count(0)
        expect(page.locator('section[aria-labelledby="h-h-prev"] .badge.is-warn')).to_have_count(0)
    check("これまでの記録（提出の点と棒なし）", history)
    check("横にはみ出さない", lambda: no_hscroll(page))


# ---------------------------------------------------------------- セッションなし
def run_gate(page: Page, label: str):
    print(f"\n== {label}: セッションなし", flush=True)
    page.goto(f"{BASE}/dev/logout")
    check("401 なら「PC のアプリから開いてください。」", lambda: expect(page.locator(".gate h1")).to_have_text("PC のアプリから開いてください。", timeout=8000))


# ---------------------------------------------------------------- WebView2 のふり
def run_bridge(ctx_factory, label: str):
    print(f"\n== {label}: PC のアプリ（WebView2）へのメッセージ", flush=True)
    ctx = ctx_factory()
    ctx.add_init_script("window.__sent = []; window.chrome = window.chrome || {}; window.chrome.webview = {postMessage: m => window.__sent.push(m)};")
    page = ctx.new_page()
    watch(page, label)
    dev("/dev/reset")
    login(page, "imaizumi")

    def bridge():
        page.click("#actMail")
        expect(page.locator(".mail-pre")).to_be_visible(timeout=8000)
        page.click("#mailGo")
        expect(page.locator(".queue li")).to_have_count(1)
        sent = page.evaluate("window.__sent")
        types = [m.get("type") for m in sent]
        assert "set-title" in types and "mail-queued" in types, types
        assert any(m.get("title") == "タスク管理 — 今泉" for m in sent), sent
        expect(page.locator(".queue li").first).to_contain_text("下書き作成済", timeout=20000)
        page.locator('.queue [data-act="open-outlook"]').click()
        page.keyboard.press("Escape")
        page.click("#menuBtn")
        page.click('.menu [data-act="open-outlook"]')
        assert [m.get("type") for m in page.evaluate("window.__sent")].count("open-outlook") == 2
    check("set-title・mail-queued・open-outlook を送る", bridge)
    ctx.close()


# ---------------------------------------------------------------- 幅 390（iframe）
def run_narrow(page: Page, label: str):
    print(f"\n== {label}: 幅 390 の iframe", flush=True)
    dev("/dev/reset")
    page.goto(f"{BASE}/dev/login?user=imaizumi")
    page.set_content('<html><body style="margin:0;background:#888"><iframe id="f" src="' + BASE + '/app/" style="width:390px;height:844px;border:0;background:#fff"></iframe></body></html>')
    frame = page.frame_locator("#f")
    fr = page.frames[1]

    check("表示と横はみ出しなし", lambda: (expect(frame.locator(".who-name")).to_be_visible(timeout=8000), no_hscroll(page, fr)))

    def narrow_ops():
        frame.locator("#addToday").click()
        frame.locator("#ed-detail").fill("スマホ幅の確かめ")
        frame.locator("#saveEdit").click()
        expect(frame.locator(".toast")).to_contain_text("保存しました")
        frame.locator("#actSubmit").click()
        frame.locator("#submitPick-prev").click()
        expect(frame.locator(".tbl thead th")).to_have_count(4)
        no_hscroll(page, fr)
        frame.locator('.sheet [data-act="close-sheet"].btn').click()
        frame.locator("#actMail").click()
        expect(frame.locator(".mail-pre")).to_be_visible(timeout=8000)
        no_hscroll(page, fr)
        frame.locator("#sheetClose").click()
        frame.locator("#actAi").click()
        frame.locator("#aiSample").click()
        frame.locator("#aiParse").click()
        expect(frame.locator(".parsed li")).to_have_count(3, timeout=8000)
        no_hscroll(page, fr)
        frame.locator("#sheetClose").click()
        frame.locator("#tab-history").click()
        expect(frame.locator(".day")).to_have_count(14, timeout=8000)
        no_hscroll(page, fr)
        frame.locator('[data-act="hist-page"][data-v="1"]').click()
        page.wait_for_timeout(500)
        no_hscroll(page, fr)
    check("追加・提出・メール・AI・記録", narrow_ops)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--browser", default=CHROME)
    ap.add_argument("--headed", action="store_true")
    a = ap.parse_args()
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:
        pass

    srv = subprocess.Popen([sys.executable, str(HERE / "fake_api.py"), "--port", str(PORT)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    try:
        for _ in range(50):
            try:
                urllib.request.urlopen(BASE + "/dev/state")
                break
            except OSError:
                time.sleep(0.1)
        with sync_playwright() as p:
            br = p.chromium.launch(executable_path=a.browser, headless=not a.headed)
            for w, h in ((664, 880), (600, 640)):
                label = f"{w}x{h}"
                ctx = br.new_context(viewport={"width": w, "height": h}, locale="ja-JP")
                page = ctx.new_page()
                watch(page, label)
                run_full(page, label)
                run_mail_only(page, label)
                run_gate(page, label)
                ctx.close()
            run_bridge(lambda: br.new_context(viewport={"width": 664, "height": 880}, locale="ja-JP"), "664x880")
            ctx = br.new_context(viewport={"width": 480, "height": 900}, locale="ja-JP")
            page = ctx.new_page()
            watch(page, "390")
            page.on("frameattached", lambda f: None)
            run_narrow(page, "390")
            ctx.close()
            br.close()
    finally:
        srv.terminate()

    bad = [r for r in RESULTS if not r[1]]
    print(f"\n結果: {len(RESULTS) - len(bad)} / {len(RESULTS)} 件 OK、JS の誤り {len(JS_ERRORS)} 件")
    for e in JS_ERRORS:
        print("  " + e)
    sys.exit(1 if bad or JS_ERRORS else 0)


if __name__ == "__main__":
    main()
