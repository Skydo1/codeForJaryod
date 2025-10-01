from selenium import webdriver
from selenium.webdriver.common.by import By
from bs4 import BeautifulSoup

import requests
import pandas as pd

hazard_categories = {
    "Ground / strata failure": ["strata", "ground", "slope", "rock fall"],
    "Fire and explosion": ["fire", "explosion", "flammable", "ignition"],
    "Mobile equipment": ["truck", "vehicle", "mobile", "haul", "dozer"],
    "Inappropriate emergency response": ["emergency", "evacuation", "rescue"],
    "Inrush and outburst": ["inrush", "outburst"],
    "Explosives and shotfiring": ["blast", "explosive", "detonator", "shotfire"],
    "Inadequate energy isolation": ["lockout", "isolation", "tag out"],
    "Working at height": ["fall", "height", "scaffold", "ladder"],
    "Lifting and cranage": ["crane", "lift", "hoist", "rigging"],
    "Confined space": ["confined space"],
    "Tyre and Rim": ["tyre", "rim"],
    "Electrical safety": ["electric", "arc flash", "cable"],
    "Structural failure": ["collapse", "structure", "building", "conveyor"],
}

def classify_hazard(text):
    text_l = text.lower()
    for category, keywords in hazard_categories.items():
        if any(k in text_l for k in keywords):
            return category
    return "Other"

url = "https://deedi-search.squiz.cloud/s/search.json"
params = {
    "collection": "daf~sp-rshq-safety-notices",
    "query": "",
    "meta_d1day": "",
    "meta_d1month": "",
    "meta_d1year": "",
    "meta_d2day": "",
    "meta_d2month": "",
    "meta_d2year": "",
    "meta_A_or": "Exploration CoalminesAG Coalmines CoalminesBG Coalmines Exploration ExplosivesFW Explosives ExplosivesMQ Explosives ExplosivesOther Explosives MineralminesAG Mineralmines Metalliferousmines MineralminesBG Mineralmines Metalliferousmines Quarries Quarryoperations PetroleumandgasUS Petroleumandgas PetroleumandgasMS Petroleumandgas PetroleumandgasGWD Petroleumandgas",
    "meta_H_or": "",
    "meta_L_or": "",
    "sort": "date",
    "num_ranks": "1000",   # 一次最多拉1000条
    "MBL": "1000"
}


resp = requests.get(url, params=params)
data = resp.json()

articles = []
for item in data.get("response", {}).get("resultPacket", {}).get("results", []):
    title = item.get("title")
    link = item.get("liveUrl")
    summary = item.get("summary")
    date = item.get("date")

    articles.append({
        "title": title,
        "url": link,
        "summary": summary,
        "date": date
    })

df = pd.DataFrame(articles)
df.to_excel("arcticels.xlsx", index=False)
print("✅ Saved to arcticels.xlsx")

rows=[]

for i, article in enumerate(articles, 1):
    url =  article.get("url")
    title = article.get("title").split("|")[0].strip()
    try:
        r = requests.get(url)
        soup = BeautifulSoup(r.text, "html.parser")
        learnings = []
        ul, ol, div = None, None, None  
        p_tag = soup.find("p", class_="sub-title")
        main_title = soup.find("h1").get_text(strip=True)
        h2 = soup.find("h2", string="Learnings")
        if not h2:
            h2 = soup.find("h2", string="Recommendations")

        text = p_tag.get_text(" ", strip=True) if p_tag else ""  # <--- 统一定义
       # 先找 span 判断类别
        span = p_tag.find("span") if p_tag else None
        if span:
            category = span.get_text(strip=True)
        else:
            text = p_tag.get_text(" ", strip=True) if p_tag else ""
            if "bulletin" in text.lower():
                category = "Bulletin"
            elif "alert" in text.lower():
                category = "Alert"
            else:
                category = "Unknown"

        # 分割竖线获取各部分
        parts = [p.strip() for p in p_tag.get_text(" ", strip=True).split("|")] if p_tag else []

        # 提取日期
        date = None
        for part in parts:
            import re
            if re.search(r"\d{1,2}\s+\w+\s+\d{4}", part):
                date = part
                break
        
                # 提取编号/版本
        no_version = None
        match = re.search(r"(No\.[^|]+)", text, re.I)
        if match:
            no_version = match.group(1).strip()
            
        # if category.lower() == "alert":
        #     # Alert 通常是 No.xxx V x，一次匹配完整
        #     match = re.search(r"(No\.\s*\d+\s*V\s*\S+)", text, re.I)
        #     if match:
        #         no_version = match.group(1)                  # 提取匹配的文本
        #         no_version = " ".join(no_version.split())   # 去掉换行和多余空格
        # elif category.lower() == "bulletin":
        #     # Bulletin 只要 No.xxx
        #     match = re.search(r"(No\.\s*\d+)", text, re.I)
        #     if match:
        #         no_version = match.group(1).replace("\n", " ").strip()

        # 提取主要标题（去掉 alert/bulletin/no/version）
        title_part = parts[0] if parts else ""
        division = re.sub(r"\b(alert|bulletin|no\.\s*\d+|version\s*\d+)\b", "", title_part, flags=re.I).strip()

        # if h2:
        #     print(h2)
        #     ul = h2.find_next_sibling("ul")  # 找到紧跟在 h2 后的 ul
        #     ol = h2.find_next_sibling("ol")  # 找到紧跟在 h2 后的 ul
        #     div = h2.find_next_sibling("div")  # 找到紧跟在 h2 后的 ul
            
        # if ol:
        #     learnings = [li.get_text(strip=True) for li in ol.find_all("li")]
        # elif ul:
        #     learnings = [li.get_text(strip=True) for li in ul.find_all("li")]
        # elif div:
            
        #     inner_ul = div.find("ul")  # 找到 div 里的第一个 ul
        #     if inner_ul:
        #         learnings = [li.get_text(strip=True) for li in inner_ul.find_all("li")]
        #     print(learnings)

        nearest_list = None

        # 遍历 h2 后面所有节点，直到遇到下一个 h2/h3
        if h2:
            for sib in h2.find_all_next():
                if sib.name in ("h2", "h3") and sib != h2:
                    break  # 到达下一个标题，停止
                if sib.name in ("ul", "ol"):
                    nearest_list = sib
                    break
                if sib.name == "div":
                    inner = sib.find(["ul", "ol"])
                    if inner:
                        nearest_list = inner
                        break
        checksum = False
        if nearest_list:
            checksum = True
            learnings = [li.get_text(strip=True) for li in nearest_list.find_all("li")]


        # # Recommendations
        # recs = []
        # for li in soup.find_all("li"):
        #     recs.append(li.get_text(strip=True))
        # if not recs:
        #     paras = soup.find_all("p")
        #     recs = [p.get_text(strip=True) for p in paras if "should" in p.get_text().lower()]
    
                
        h1_tag = soup.find("h1")
        content_after_h1 = []

        if h1_tag:
            # 包括 h1 本身
            all_tags = [h1_tag] + list(h1_tag.find_next_siblings())
            for tag in all_tags:
                text = tag.get_text(" ", strip=True)
                if text:
                    content_after_h1.append({
                        "tag": tag.name,
                        "text": text
            })

        # print(f"Title: {division}")
        # print(f"Date: {date}")
        # print(f"Category: {category}")
        # print(f"version: {no_version}")
        # print(f"arrat: {learnings}")
        for rec in h1_tag:
            this_rec=classify_hazard(rec)
            if this_rec != "Other":
                break
        # print(f"rec: {this_rec}")
        print(i)

        learnings_str = "• " + "\n• ".join(learnings) if learnings else ""
        

        

        # 你原来提取变量之后，加这一段
        rows.append({ 
            "SafteyNo": no_version,
            "Date": date,
            "Title": main_title,
            "Category": category,
            "Hazard Category": this_rec,
            "Learnings": learnings_str,
            "Divison": division,
            "Article": url,
            "learning_Section_Check":  checksum          
        })    

    except Exception as e:
        print(f"Failed {url}: {e}")
            
    df = pd.DataFrame(rows)
    df.to_excel("safety_notices_2.xlsx", index=False)
    print("✅ Saved to safety_notices.xlsx")








# df = pd.DataFrame(all_rows)
# df.to_excel("rshq_articles.xlsx", index=False)
# print("✅ Saved rshq_articles.xlsx")



# print(f"已抓取 {len(rows)} 篇文章，保存到 safety_notices.xlsx")
