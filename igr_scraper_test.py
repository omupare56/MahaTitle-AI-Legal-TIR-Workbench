import os
import re
import requests
from bs4 import BeautifulSoup
from PIL import Image
from io import BytesIO
import pandas as pd
import easyocr

class IGRScraper:
    def __init__(self):
        self.session = requests.Session()
        self.base_url = 'https://freesearchigrservice.maharashtra.gov.in/'
        
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10.15; rv:160.0) Gecko/20100101 Firefox/160.0',
            'Accept': '*/*',
            'Accept-Language': 'en-US,en;q=0.9',
            'Connection': 'keep-alive',
            'Origin': 'https://freesearchigrservice.maharashtra.gov.in',
            'Referer': 'https://freesearchigrservice.maharashtra.gov.in/'
        }
        
        self.ajax_headers = self.headers.copy()
        self.ajax_headers.update({
            'X-Requested-With': 'XMLHttpRequest',
            'X-MicrosoftAjax': 'Delta=true',
            'Content-Type': 'application/x-www-form-urlencoded; charset=utf-8',
            'Cache-Control': 'no-cache'
        })
        
        self.current_html = ""
        self.captcha_url = None
        self.all_records = []
        self.headers_list = []
        self.total_pages = 1
        
        print("Initializing EasyOCR Reader...")
        self.reader = easyocr.Reader(['en'], gpu=False)
        
        self.output_dir = "IndexII_Downloads"
        os.makedirs(self.output_dir, exist_ok=True)

    def extract_dynamic_form_data(self):
        soup = BeautifulSoup(self.current_html, 'html.parser')
        form_data = {}
        for tag in soup.find_all(['input', 'select']):
            name = tag.get('name')
            if not name:
                continue
            if tag.name == 'select':
                selected = tag.find('option', selected=True)
                if selected:
                    form_data[name] = selected.get('value', '')
                else:
                    first_opt = tag.find('option')
                    form_data[name] = first_opt.get('value', '') if first_opt else ''
            elif tag.name == 'input':
                type_ = tag.get('type', '').lower()
                if type_ in ['submit', 'button', 'image']:
                    continue
                form_data[name] = tag.get('value', '')
        return form_data

    def parse_delta_response(self, text):
        parts = text.split('|')
        soup = BeautifulSoup(self.current_html, 'html.parser')
        
        for i in range(len(parts)):
            if parts[i] == 'hiddenField':
                field_id = parts[i+1]
                field_value = parts[i+2]
                elem = soup.find('input', id=field_id)
                if elem:
                    elem['value'] = field_value
                else:
                    new_tag = soup.new_tag("input", type="hidden", id=field_id, name=field_id, value=field_value)
                    if soup.body:
                        soup.body.append(new_tag)
                        
            elif parts[i] == 'updatePanel':
                panel_id = parts[i+1]
                panel_html = parts[i+2]
                panel_elem = soup.find(id=panel_id)
                
                if panel_elem:
                    panel_elem.clear()
                    new_soup = BeautifulSoup(panel_html, 'html.parser')
                    panel_elem.append(new_soup)
                
                captcha_img = BeautifulSoup(panel_html, 'html.parser').find('img', id='imgCaptcha_new')
                if captcha_img and captcha_img.get('src'):
                    self.captcha_url = captcha_img.get('src')

        self.current_html = str(soup)

    def do_post(self, trigger_control, override_fields=None):
        payload = self.extract_dynamic_form_data()
        payload['ScriptManager1'] = f'UpMain|{trigger_control}'
        payload['__EVENTTARGET'] = trigger_control
        payload['__EVENTARGUMENT'] = ''
        payload['__ASYNCPOST'] = 'true'
        
        if override_fields:
            payload.update(override_fields)
            
        resp = self.session.post(self.base_url, data=payload, headers=self.ajax_headers)
        self.parse_delta_response(resp.text)
        return resp

    def do_grid_post(self, event_target, event_argument):
        payload = self.extract_dynamic_form_data()
        payload['ScriptManager1'] = f'upRegistrationGrid|{event_target}'
        payload['__EVENTTARGET'] = event_target
        payload['__EVENTARGUMENT'] = event_argument
        payload['__ASYNCPOST'] = 'true'
        
        resp = self.session.post(self.base_url, data=payload, headers=self.ajax_headers)
        self.parse_delta_response(resp.text)
        return resp

    def download_index2(self, row_idx, doc_no, status, current_page_arg):
        if str(status).strip() == '4':
            report_url = f"{self.base_url}isaritaHTMLReportSuchiKramank2_RegLive.aspx"
        elif str(status).strip() == '5':
            report_url = f"{self.base_url}rptIndex2_regLive.aspx"
        elif str(status).strip() == '6':
            report_url = f"{self.base_url}rptIndex2_regLive.aspx"
        else:
            report_url = f"{self.base_url}isaritaHTMLReportSuchiKramank2_RegLive.aspx"

        print(f"   🔍 Downloading Index II for DocNo: {doc_no} (Status: {status})...")
        
        self.do_grid_post('RegistrationGrid', f'indexII${row_idx}')
        resp = self.session.get(report_url, headers=self.headers)
        
        safe_doc_no = re.sub(r'[\\/*?:"<>|]', "_", str(doc_no))
        filepath = os.path.join(self.output_dir, f"Doc_{safe_doc_no}.html")
        
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write(resp.text)
            
        if current_page_arg:
            self.do_grid_post('RegistrationGrid', current_page_arg)
            
        return filepath

    def calculate_total_pages(self, pager_row):
        if not pager_row:
            return 1
        page_links = pager_row.find_all(['a', 'span'])
        max_pg = 1
        for tag in page_links:
            text = tag.text.strip()
            if text.isdigit():
                max_pg = max(max_pg, int(text))
        return max_pg

    def process_current_page(self, current_page_arg="", page_num=1):
        soup = BeautifulSoup(self.current_html, 'html.parser')
        grid_panel = soup.find(id='upRegistrationGrid')
        if not grid_panel:
            return False, ""
            
        table = grid_panel.find('table', id='RegistrationGrid')
        if not table:
            return False, ""
            
        rows = table.find_all('tr')
        if len(rows) <= 1:
            return False, ""
            
        if not self.headers_list:
            headers = [th.text.strip() for th in rows[0].find_all('th') if th.text.strip() != 'IndexII']
            headers.append('Index II Link')
            self.headers_list = headers

        data_rows = []
        pager_row = None
        
        for r in rows[1:]:
            if r.find('table') and r.find('a', href=re.compile(r'Page\$')):
                pager_row = r
            else:
                tds = r.find_all('td')
                if len(tds) >= 1 and tds[0].text.strip().isdigit() and len(tds[0].text.strip()) > 1:
                    data_rows.append(r)

        if page_num == 1 and pager_row:
            self.total_pages = self.calculate_total_pages(pager_row)
            display_pages = str(self.total_pages) if self.total_pages < 10 else "10+"
            print(f"📊 Total Available Pages in Search: {display_pages}")

        print(f"   -> Processing {len(data_rows)} valid records on Page {page_num}...")

        for idx, row in enumerate(data_rows):
            cols = row.find_all('td')
            if len(cols) < 2: continue
            
            doc_no = cols[0].text.strip()
            status = cols[-2].text.strip() if len(cols) >= 2 else "4"
            row_data = [col.text.strip() for col in cols[:-1]]
            
            try:
                local_path = self.download_index2(row_idx=idx, doc_no=doc_no, status=status, current_page_arg=current_page_arg)
                link_html = f'<a href="{local_path}" target="_blank">📄 View Index II</a>'
                row_data.append(link_html)
            except Exception as e:
                print(f"      [!] Failed IndexII for Doc {doc_no}: {e}")
                row_data.append("Error")
                
            self.all_records.append(row_data)

        next_page_exists = False
        next_page_arg = ""
        
        if page_num < self.total_pages:
            next_page_num = page_num + 1
            next_page_exists = True
            next_page_arg = f"Page${next_page_num}"

        return next_page_exists, next_page_arg

    def build_dashboard(self):
        df = pd.DataFrame(self.all_records, columns=self.headers_list)
        df.to_csv("Combined_Search_Results.csv", index=False, encoding='utf-8-sig')
        
        html_table = df.to_html(index=False, escape=False, classes='display" id="igrTable')
        dashboard_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="utf-8">
            <title>IGR Records Dashboard</title>
            <link rel="stylesheet" href="https://cdn.datatables.net/1.13.6/css/jquery.dataTables.min.css">
            <script src="https://code.jquery.com/jquery-3.7.0.min.js"></script>
            <script src="https://cdn.datatables.net/1.13.6/js/jquery.dataTables.min.js"></script>
            <style>body {{ font-family: sans-serif; padding: 20px; }}</style>
        </head>
        <body>
            <h2>Maharashtra IGR Search Dashboard</h2>
            <p>Total Records Collected: {len(self.all_records)}</p>
            {html_table}
            <script>
                $(document).ready(function() {{
                    $('#igrTable').DataTable({{"pageLength": 25}});
                }});
            </script>
        </body>
        </html>
        """
        with open("Offline_Dashboard.html", "w", encoding='utf-8') as f:
            f.write(dashboard_html)
        print("\n📁 Successfully generated 'Offline_Dashboard.html' and 'Combined_Search_Results.csv'!")

    def run(self, district_id="1", tahsil_id="7 ", village_name="बोऱ्हाडेवाडी", year="2023", property_no="191"):
        print("[1/8] Loading Initial Page...")
        resp = self.session.get(self.base_url, headers=self.headers)
        self.current_html = resp.text
        
        print("[2/8] Selecting 'Rest of Maharashtra' region...")
        self.do_post("btnOtherdistrictSearch", {'btnOtherdistrictSearch': 'Rest of Maharashtra / उर्वरित महाराष्ट्र'})

        print(f"[3/8] Selecting District ({district_id})...")
        self.do_post("ddlDistrict1", {'__EVENTTARGET': 'ddlDistrict1', 'ddlDistrict1': district_id})

        print(f"[4/8] Selecting Tahsil ('{tahsil_id}')...")
        self.do_post("ddltahsil", {'__EVENTTARGET': 'ddltahsil', 'ddltahsil': tahsil_id})

        print(f"[5/8] Selecting Village ({village_name})...")
        self.do_post("ddlvillage", {'__EVENTTARGET': 'ddlvillage', 'ddlvillage': village_name})

        if not self.captcha_url:
            print("❌ CAPTCHA URL not found. Exiting.")
            return

        print("[6/8] Fetching CAPTCHA & Solving with EasyOCR...")
        full_captcha_url = self.base_url + self.captcha_url
        captcha_resp = self.session.get(full_captcha_url, headers=self.headers)
        
        img_bytes = captcha_resp.content
        ocr_results = self.reader.readtext(img_bytes, detail=0)
        captcha_text = "".join(ocr_results).strip()
        captcha_text = re.sub(r'[^a-zA-Z0-9]', '', captcha_text)

        print(f"🤖 EasyOCR Detected CAPTCHA: '{captcha_text}'")

        if len(captcha_text) != 6:
            print(f"⚠️ Detected length is {len(captcha_text)} characters (expected 6). Falling back to manual entry.")
            img = Image.open(BytesIO(img_bytes))
            img.show()
            captcha_text = input("👉 Enter CAPTCHA manually: ").strip()
        else:
            print("✅ EasyOCR successfully read a 6-character CAPTCHA!")

        print(f"[7/8] Submitting Search for Property No: {property_no}...")
        self.do_post(
            trigger_control="btnSearch_RestMaha",
            override_fields={
                'ScriptManager1': 'UpMain|btnSearch_RestMaha',
                'btnSearch_RestMaha': 'शोध / Search',
                'txtImg1': captcha_text,
                'ddlFromYear1': year,
                'txtAttributeValue1': property_no,
                'FS_PropertyNumber': '',
                'FS_IGR_FLAG': ''
            }
        )

        print("[8/8] Processing All Pages, Downloading Index II Copies, and Compiling Dashboard...")
        page_num = 1
        current_page_arg = ""
        has_next, next_arg = self.process_current_page(current_page_arg, page_num=page_num)
        
        while has_next:
            page_num += 1
            current_page_arg = next_arg
            print(f"📄 Navigating to Page {page_num} ({next_arg})...")
            self.do_grid_post('RegistrationGrid', next_arg)
            has_next, next_arg = self.process_current_page(current_page_arg, page_num=page_num)

        if self.all_records:
            self.build_dashboard()
        else:
            print("⚠️ No records found to compile dashboard.")

if __name__ == "__main__":
    scraper = IGRScraper()
    scraper.run(
        district_id="1",
        tahsil_id="7 ", 
        village_name="बोऱ्हाडेवाडी",
        year="2023",
        property_no="191"
    )
