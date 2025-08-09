import json
import styleSheet
import re
import time

from Tool import FileIO, DocxExtension, Auxiliary
from docx.document import Document as TDocument
from docx import Document
from docx.oxml.ns import qn
from datetime import datetime
from dateutil.relativedelta import relativedelta
from docx.enum.text import WD_BREAK
from docx.shared import Cm, Inches, Pt
from docxtpl import DocxTemplate
from docxtpl import InlineImage

"""
開發註解, 為克服footnote的植入問題, 引用python-docx-2023的套件(強調，不是原本的python-docx套件)
並為進一步克服標記數字上標的style問題
直接異動第三方源代碼兩處：
C:\\Users\\User\\AppData\\Roaming\Python\\Python311\\site-packages\\docx\\text\\paragraph.py 第61~65行
C:\\Users\\User\\AppData\\Roaming\\Python\\Python311\\site-packages\\docx\\oxml\\text\\run.py 第105~108行
"""
tpl = DocxTemplate("word_template.docx")
user_input = FileIO.readInputJson()
img_list = FileIO.readInputImages(user_input["dir_regx"])
associate_platform_urls = []  # 後續加入註腳時使用
posts_urls = []  # 後續加入註腳時使用
posts_texts_after_footnote = []  # 加入註腳後補上後續的文字內容
post_detail_list = []  # 為填充模板中的表格所用

# word模板會使用到的所有參數
context = {
    "big_title": f"臉書粉專「{user_input['target_name']}」有關狀況",
    "basic_information": "一、基本資料",
    "part1_subtitles": [],
    "contents": [],
    "net_platforms": [],
    "social_network_analyze": "二、社群網路分析",
    "part2_subtitles": [],
    "posts": [],
    "word_cloud_text": f"圖1臉書「{user_input['target_name']}」熱詞分析",
    "manager_pic": "",
    "homepage_pic": "",
    "word_cloud_pic": "",
    "analyze": "三、研析",
    "attachment_1": f"表1、臉書粉專「{user_input['target_name']}」貼文列表（附件1）",
    "attachment_2": f"表2、臉書粉專「{user_input['target_name']}」的綜整熱詞排序",
    "analyze_subtitles": [
        ("代定", "代定"),
        ("代定", "代定"),
        ("由中共網軍創建假帳號散布貼文", "佔位符"),
        ("貼文受眾鎖定泛藍、反綠、國內地方性社團", "佔位符"),
    ],
    "fake_account_text": "",
    "been_sharer_text": "",
    "tag_list": [],
    "post_detail_list": [],
}

# 基本資料列項
context["part1_subtitles"].append(("成立時間", f"{user_input['found_date']}"))
context["part1_subtitles"].append(("管理員組織", f"{user_input['org_member']}"))
context["manager_pic"] = InlineImage(
    tpl, img_list.pop(0), width=Inches(5.0), height=Inches(3.0)
)
context["part1_subtitles"].append(("首頁貼圖", f"缺圖"))
context["homepage_pic"] = InlineImage(
    tpl, img_list.pop(0), width=Inches(5.5), height=Inches(3.5)
)
context["part1_subtitles"].append(("網址", f"{user_input['target_url']}"))
context["part1_subtitles"].append(("相關網路平臺", f"佔位符"))

for idx, platform in enumerate(user_input["associate_platform"]):
    context["net_platforms"].append(
        (
            f"{platform['platform_type']}「{platform['platform_name']}」",
            InlineImage(tpl, img_list.pop(0), width=Inches(5.0), height=Inches(3.0)),
        )
    )
    associate_platform_urls.append(platform["platform_url"])
    # a = temp.add_footnote(text=platform["platform_url"])
    # platform_last_paragraph = temp
    # #  為特定文字添加超連結
    # hyperlink = DocxExtension.add_hyperlink(
    #     paragraph=temp,
    #     url=platform["platform_url"],
    #     text=f"{platform['platform_type']}「{platform['platform_name']}」",
    #     color="0377fc",
    #     underline=True,
    # )

overview_text = (
    f"迄至{Auxiliary.date_convert(datetime.now(),need_hour=False)}，粉絲數(追蹤者)為{user_input['target_overview']['fans_number']}人次、"
    + f"按讚數為{user_input['target_overview']['thumbs_number']}人次，"
    + f"內容以論述{user_input['target_overview']['summary']}為主軸，"
    + f"其中參雜反獨統一或特定政治立場之文章，疑似使用網軍帳號作為導流及操作網路風向；"
    + f"該粉絲專頁{user_input['target_overview']['post_freq']}貼文，"
    + f"按讚、評論及轉貼分享數達數十次至數千次不等，對於網路聲量操作具一定影響力。"
)
context["part1_subtitles"].append(("粉專概況", f"{overview_text}"))


# 匯入資源(已針對分享數與按讚數進行貼文排序)
data_dict, sorted_data_dict = FileIO.readInputPostSummaryExcel(user_input["dir_regx"])
start_time = Auxiliary.date_convert(
    datetime.strptime(data_dict["時間"][-1].split(" ")[0], "%Y-%m-%d"), need_hour=False
)
end_time = Auxiliary.date_convert(
    datetime.strptime(data_dict["時間"][0].split(" ")[0], "%Y-%m-%d"), need_hour=False
)

analyze_method_text = (
    f"以「{user_input['target_name']}」社群為標的，選定{start_time}至{end_time}"
    + f"發表之{len(data_dict['id']):,}則貼文(表1)，"
    + f"以此資料來源管道為研究媒介，利用軟體蒐集平臺貼文「轉貼分享」數據，"
    + f"分析臉書粉專「{user_input['target_name']}」與其他帳號的傳播力、路徑及方向等資訊。"
)
context["part2_subtitles"].append(("分析方法", analyze_method_text))
context["part2_subtitles"].append(
    ("貼文內容(取最高10則分享數，按讚數為次要排序)", "佔位符")
)

#  處理貼文的內容敘述區時，前半段僅填充到註腳前的部分，後半部分先記錄起來，待註腳加入後再補上
for idx in range(0, 5):

    # 含中文字樣的自訂日期格式
    the_time = Auxiliary.date_convert(
        datetime.strptime(sorted_data_dict["時間"][idx], "%Y-%m-%d %H:%M:%S"),
        need_hour=True,
    )
    content: str = str(sorted_data_dict["內容"][idx]).replace("\n", "")
    if len(content) > 70:
        content = content[:71] + "…"
    text_before_footnote = f"{the_time}發表貼文"
    posts_urls.append(sorted_data_dict["文章網址"][idx])
    text_after_footnote = ""
    if content == "nan":
        text_after_footnote = (
            f"，此貼文無文字內容，"
            + f"轉貼分享{format(int(sorted_data_dict['分享數'][idx]),',')}人次，按讚{format(int(sorted_data_dict['按讚數'][idx]),',')}人次，留言{format(int(sorted_data_dict['留言數'][idx]),',')}則。"
        )
    else:
        content_parse_list = Auxiliary.parse_sentence_from_emoji(content)
        text_after_footnote = (
            f"，內容略以{'、'.join(content_parse_list)}，"
            + f"轉貼分享{format(int(sorted_data_dict['分享數'][idx]),',')}人次，按讚{format(int(sorted_data_dict['按讚數'][idx]),',')}人次，留言{format(int(sorted_data_dict['留言數'][idx]),',')}則。"
        )
    posts_texts_after_footnote.append(text_after_footnote)
    context["posts"].append(
        (
            f"{text_before_footnote}",
            InlineImage(tpl, img_list.pop(0), width=Inches(5.0), height=Inches(6.0)),
        )
    )
    minguo_date = datetime.strptime(
        sorted_data_dict["時間"][idx], "%Y-%m-%d %H:%M:%S"
    ) - relativedelta(years=1911)
    temp_dict = {
        "date": f"{minguo_date.year}-{minguo_date.strftime('%m-%d %H:%M:%S')}",
        "content": content,
        "thumb": sorted_data_dict["按讚數"][idx],
        "comment": sorted_data_dict["留言數"][idx],
        "share": sorted_data_dict["分享數"][idx],
        "url": sorted_data_dict["文章網址"][idx],
    }
    post_detail_list.append(temp_dict)

context["post_detail_list"] = post_detail_list
tag_dict = FileIO.readInputTagSummaryExcel(user_input["dir_regx"])

tag_concat_list = [f"「{tag_dict['斷詞'][idx]}」" for idx in range(0, 10)]

tag_text = (
    f"圖1係以前開{len(data_dict['id']):,}則貼文分析輿情關鍵字，其中"
    + "、".join(tag_concat_list)
    + f"等獲較高聲量（表2），顯示該粉專係以{user_input['tag_associate_topic']}相關議題為主要操作標的在社群網絡宣傳。"
)
context["part2_subtitles"].append(("輿情熱詞分析", tag_text))
context["word_cloud_pic"] = InlineImage(tpl, img_list.pop(0), width=Inches(5.0), height=Inches(5.0))
sharer_dict, been_sharer_dict = FileIO.readInputDataParseSummaryExcel(user_input["dir_regx"])
total_share_count = sum(sharer_dict["分享次數"])
share_people_count = len(sharer_dict["分享次數"])
sharer_concat_list = [
    f"「{sharer_dict['分享者名稱'][idx]}」({sharer_dict['分享次數'][idx]}次)"
    for idx in range(0, 10)
]
share_content = (
    f"該粉專貼文總計次{format(total_share_count,',')}次分享，主要導流帳號包括"
    + "、".join(sharer_concat_list)
    + f"等{format(share_people_count,',')}個，該些帳號多使用非本人照片為頭像、帳號簡介及發文使用簡體及繁體中文，研係中共委由兩岸網軍創設大量假帳號進行「協同性造假行為」，頻繁分享貼文至個人專頁或各大臉書社團，且{format(share_people_count,',')}個假帳號中分享次數多集中在前百分之十，後續針對前百分之十的分享帳號清查其他同集團粉絲專頁。"
)
context["fake_account_text"] = share_content

been_sharer_count = len(been_sharer_dict["被分享次數"])
been_sharer_concat_list = [
    f"「{been_sharer_dict['被分享者'][idx]}」" for idx in range(0, 20)
]
been_sharer_content = (
    f"該粉專貼文多以反獨、反政府政策為主，且被大量轉傳至"
    + "、".join(been_sharer_concat_list)
    + f"等{been_sharer_count}個臉書社團，顯示其散布對象多係泛藍及地方性社團成員。"
)
context["been_sharer_text"] = been_sharer_content


# 附件列項
tag_temp_list = []

#  整理出共50個熱詞，並以兩排的形式呈現(1~25+26~50)
for idx in range(0, 50):
    data = {
        "index": str(idx + 1),
        "word": tag_dict["斷詞"][idx],
        "count": tag_dict["詞頻"][idx],
    }
    remain = idx % 25
    if idx < 25:
        tag_temp_list.append([data])
    else:
        tag_temp_list[remain].append(data)
context["tag_list"] = tag_temp_list

tpl.render(context)
tpl.save(f"{user_input['target_name']}.docx")


tpl_doc: TDocument = Document(f"{user_input['target_name']}.docx")
DocxExtension.setup_layout_setting(tpl_doc)
DocxExtension.add_page_number(tpl_doc)

# 添加註腳，並補上註腳後需要的其餘文字敘述
for ppp in tpl_doc.paragraphs:
    if "臉書社團「" in ppp.text:
        ppp.add_footnote(associate_platform_urls.pop(0))
    elif "發表貼文" in ppp.text:
        ppp.add_footnote(posts_urls.pop(0))
        sentence = ppp.add_run(posts_texts_after_footnote.pop(0))
        sentence.font.size = Pt(18)
        sentence.font.name = "標楷體"
        sentence._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
tpl_doc.save(f"{user_input['target_name']}.docx")
