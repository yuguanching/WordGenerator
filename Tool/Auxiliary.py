import emoji
import re
from datetime import datetime
from dateutil.relativedelta import relativedelta


def date_convert(date: datetime, need_hour: bool) -> str:
    date = date - relativedelta(years=1911)
    if need_hour:
        if date.hour >= 12:
            return f"{date.year}年{date.month}月{date.day}日下午{date.hour-12}時"
        else:
            return f"{date.year}年{date.month}月{date.day}日上午{date.hour}時"
    else:
        return f"{date.year}年{date.month}月{date.day}日"


def parse_sentence_from_emoji(paragraph: str) -> list:
    paragraph = paragraph.replace(" ", "")
    parse_str = emoji.replace_emoji(paragraph, replace=" ")
    str_list = parse_str.split(" ")
    has_chinese_list = []

    for substr in str_list:
        if len(re.findall(r"[\u4e00-\u9fff]+", substr)) > 0:
            has_chinese_list.append(f"「{substr}」")
    return has_chinese_list
