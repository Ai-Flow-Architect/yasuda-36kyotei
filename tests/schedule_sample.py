"""スケジュール表の見本（架空の顧問先・実物の表と同じ列と癖）。

癖＝①同じ事業所コードの本社・支店 ②事業所コードが空の行 ③12月（今月）の更新日が過ぎた行 ④メールなし・LINE IDだけ
⑤共通アドレス ⑥状態が空・プルダウンに無い言葉 ⑦更新月が読めない行 ⑧空の行。
"""
HEADER = ["更新月", "事業所コード", "事業所名", "担当者名", "メールアドレス", "メールアドレス2", "LINE ID", "1年変形",
          "メールの確認", "状態", "確認メモ", "次の更新日", "残り日数", "協定書の送付日", "返送日", "e-Gov申請日"]


def _r(month, code, name, mail="", line="", check="OK", state="未着手", memo="", sent="", back="", egov=""):
    return [str(month), str(code), name, "", mail, "", line, "", check, state, memo, "", "", sent, back, egov]


ROWS = [
    _r(1, 30, "有限会社　甲野鋳造", "a@example.invalid"),
    _r(1, 1567, "乙野工業株式会社", "b@example.invalid", check="OK（共通アドレス）"),
    _r(1, 1567, "乙野工業株式会社　さいたま支店", "b@example.invalid", check="OK（共通アドレス）", memo="本社の番号を仮入力"),
    _r(1, "", "丙野ワークセンター", check="要登録（メールなし）", memo="一覧に該当なし"),
    _r(2, 50, "有限会社　丁野屋", check="要登録（メールなし）", state="協定書を送付済み", sent="2027/01/10"),
    _r(2, 761, "株式会社　戊野", line="boono-line", check="OK（LINE）", state="返送あり", back="2027/01/20"),
    _r(3, 170, "有限会社　己野造園", "c@example.invalid", state="e-Gov申請済み", egov="2027/02/25"),
    _r(10, "", "庚野商店", check="要登録（メールなし）", memo="番号なし"),
    _r(12, 1122, "有限会社　辛野", "d@example.invalid", state=""),
    _r(12, 1433, "株式会社　壬野製菓", "e@example.invalid", state="完了"),
    _r(12, "", "癸野管理協会", check="要登録（メールなし）"),
    _r(5, 9123, "甲乙テック株式会社", "f@example.invalid", state="送付中"),
    ["十三", "9999", "更新月の書き間違い社", "", "", "", "", "", "", "", "", "", "", "", "", ""],
    [""] * 16,
]


def values():
    return [HEADER] + [list(r) for r in ROWS]
