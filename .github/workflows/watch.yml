name: 日本郵便お知らせ監視

on:
  schedule:
    # 毎時17分（日本時間も毎時17分）に実行。GitHub の混雑で数分〜十数分遅れることがあります。
    - cron: "17 * * * *"
  workflow_dispatch: {}   # Actions 画面から手動実行もできる

permissions:
  contents: write         # state.json をコミットするため

concurrency:
  group: watch
  cancel-in-progress: false

jobs:
  watch:
    runs-on: ubuntu-latest
    timeout-minutes: 10
    defaults:
      run:
        working-directory: japanpost-notice-watcher/japanpost-notice-watcher   # プログラムが入っているフォルダ
    steps:
      - uses: actions/checkout@v4

      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
          cache: pip
          cache-dependency-path: japanpost-notice-watcher/japanpost-notice-watcher/requirements.txt

      - run: pip install -r requirements.txt

      - name: お知らせを確認して Teams に通知
        env:
          TEAMS_WEBHOOK_URL: ${{ secrets.TEAMS_WEBHOOK_URL }}
        run: python watch.py

      - name: 確認結果（state.json）を保存
        run: |
          if [ -n "$(git status --porcelain state.json)" ]; then
            git config user.name "github-actions[bot]"
            git config user.email "41898282+github-actions[bot]@users.noreply.github.com"
            git add state.json
            git commit -m "お知らせの状態を更新"
            git push
          fi
