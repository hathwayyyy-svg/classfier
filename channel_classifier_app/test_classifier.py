from io import BytesIO

from openpyxl import Workbook

from classifier import classify_values, normalize_channel_name, process_workbook


def test_normalize_company_branch():
    assert (
        normalize_channel_name("潮州市潮安区新金航贸易有限公司潮枫分公司_BRA")
        == "潮州市潮安区新金航贸易有限公司"
    )


def test_normalize_outlet_suffix():
    assert (
        normalize_channel_name("斗门区井岸世纪天元通讯器材店_Indirect Retailer")
        == "斗门区井岸世纪天元通讯器材店"
    )


def test_fuzzy_match_rejects_generic_only_overlap():
    values = ["广州华怡通电子科技有限公司", "广州轩佳电子科技有限公司"]
    output, stats = classify_values(values, fuzzy_match=True, min_chars=4)
    assert output[0] != output[1]
    assert stats.category_count == 2


def test_fuzzy_match_accepts_distinctive_overlap():
    values = ["东莞市丰嘉科技有限公司", "东莞市丰嘉信息科技有限公司"]
    output, stats = classify_values(values, fuzzy_match=True, min_chars=4)
    assert output[0] == output[1]
    assert stats.category_count == 1


def test_user_workbook_end_to_end():
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "分渠道分析"
    worksheet.append(["Purchase City", "Channel Name(R)"])
    worksheet.append(["潮州市", "潮州市潮安区新金航贸易有限公司_Indirect Retailer"])
    worksheet.append(["潮州市", "潮州市潮安区新金航贸易有限公司潮枫分公司_BRA"])
    source = BytesIO()
    workbook.save(source)

    output_bytes, preview, stats = process_workbook(
        source.getvalue(),
        sheet_name="分渠道分析",
        source_column_index=2,
        output_column_name="渠道归类（主体名）",
    )
    assert len(output_bytes) > 4_000
    assert preview[0]["渠道归类（主体名）"] == "潮州市潮安区新金航贸易有限公司"
    assert preview[1]["渠道归类（主体名）"] == "潮州市潮安区新金航贸易有限公司"
    assert stats.rows == 2
