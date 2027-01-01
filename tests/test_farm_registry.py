import app_gui as g


def test_farms_from_lists_merges_and_keeps_account():
    lists = {"A": ["一场", "二场"], "B": ["二场", "三场", g.ALL_FARMS], "R": ["公司"]}
    acct = {"B": {"二场": "示例账号B"}}
    farms = g.farms_from_lists(lists, acct, ["A", "B"])
    assert [f["name"] for f in farms] == ["一场", "二场", "三场"]
    assert farms[1]["account"] == "示例账号B"
    assert all(f["type"] == g.DEFAULT_FARM_TYPES[0] for f in farms)


def test_default_types():
    assert g.DEFAULT_FARM_TYPES == ["母猪场", "后备场"]
