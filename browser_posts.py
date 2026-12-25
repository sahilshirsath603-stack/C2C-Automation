"""Read rendered search cards. No stored sessions, password handling or background sending."""
from pathlib import Path
import re
from lxml import html

def parse_cards(markup):
    root=html.fromstring(markup)
    for tag in root.xpath('//script|//style|//noscript|//aside|//nav|//*[@hidden]'):
        tag.drop_tree()
    selector='//*[@data-urn[contains(.,"urn:li:activity:")] or @data-id[contains(.,"urn:li:activity:")] or contains(@class,"feed-shared-update-v2") or @role="article" or self::article or contains(@class,"entity-result__item") or @data-view-name="feed-full-update"]'
    cards=root.xpath('//*[@role="listitem" and starts-with(@componentkey,"update-card-focus")]') or root.xpath(selector)
    if not cards:
        for author in root.xpath('//a[contains(@href,"/in/") or contains(@href,"/company/")]'):
            for el in author.iterancestors():
                if el.tag in ('main','body','html'): break
                if len(el.xpath('.//a[contains(@href,"/in/")]'))>5: break
                if len(el.text_content())>110 and el.xpath('.//button') and re.search(r'(?i)\b\d{1,3}[mh]\b',el.text_content()[:500]):
                    cards.append(el)
                    break
    if not cards:
        cards=root.xpath('//main//li[.//a[contains(@href,"/in/") or contains(@href,"/company/")]]')
    seen=set()
    for card in cards:
        if any(p in seen for p in card.iterancestors()): continue
        seen.add(card)
        if card.xpath('.//*[normalize-space(text())="Promoted"]'): continue
        def lines(el):
            return '\n'.join(v.strip() for v in el.xpath('.//text()') if v.strip())
        nodes=card.xpath('.//*[contains(@class,"update-components-text") or contains(@class,"feed-shared-update-v2__description") or @data-view-name="feed-commentary" or contains(@class,"update-components-update-v2__commentary")]')
        if card.get('componentkey','').startswith('update-card-focus'):
            paragraphs=card.xpath('.//p')
            if paragraphs:
                body=max(paragraphs,key=lambda x:len(x.text_content()))
                if len(body.text_content())>=60:
                    nodes=[body]
                    for br in body.xpath('.//br'): br.tail='\\n'+(br.tail or '')
        text=max((lines(x) for x in nodes),key=len,default='') or lines(card)
        if nodes and card.get('componentkey','').startswith('update-card-focus'):
            text=nodes[0].text_content().strip()
        if nodes:
            for addr in nodes[0].xpath('.//a[starts-with(@href,"mailto:")]/@href'):
                addr=addr[7:].split('?')[0]
                if re.fullmatch(r'[^\s@]+@[^\s@]+',addr) and addr not in text: text+='\n'+addr
        text=re.sub(r'(?m)^(?:---+|===+)\s*$','',text)
        if len(text)<20: continue
        age=re.search(r'(?im)^\s*(\d{1,3})\s*(mo|[mhdwy])\b',lines(card)[:650])
        if not age or age[2].lower() not in ('h','m') or int(age[1])*(60 if age[2].lower()=='h' else 1)>=1440: continue
        authors=card.xpath('.//a[contains(@href,"/in/")]')
        name=lines(authors[0]).split('\n')[0][:80] if authors else ''
        urn=re.search(r'urn:li:activity:\d+', ' '.join([card.get('data-urn',''),card.get('data-id','')]+card.xpath('.//a/@href')))
        url='https://www.linkedin.com/feed/update/'+urn[0]+'/' if urn else ''
        fields=['Posted: '+age[1]+age[2].lower()]
        if name and '@' not in name: fields.append('Recruiter: '+name)
        if url: fields.append('Source: '+url)
        yield url or text.casefold(), '\n'.join(fields+[text])

def collect(cli,candidate):
    from search_config import build_linkedin_search_url,build_search_query_by_mode,validate_search_url
    posts={}
    path=cli._ask('Enter for normal browser, HTML file path, or P for separate Playwright browser',default='').strip().strip('"')
    if path.lower()=='q': return ''
    if not path or path.lower()=='p':
        sc=candidate.get_search_config()
        query=build_search_query_by_mode(candidate.target_roles[0],sc,mode='recommended')
        url,_=build_linkedin_search_url(query,time_range=sc.time_range,sort_by=sc.sort_preference)
        validate_search_url(url)
    if path.lower()!='p':
        if not path:
            from linkedin_login import launch_url_single_tab
            opened,msg=launch_url_single_tab(url)
            cli.console.print(msg,markup=False)
            if not opened: return ''
            cli.console.print('Expand posts. Press Ctrl+S, choose Webpage, Complete and save. Return here and select that HTML file.')
            if cli._ask('After saving, press Enter to choose the file or q to cancel',default='').strip().lower()=='q': return ''
            from tkinter import Tk, filedialog
            window=Tk()
            try:
                window.withdraw()
                window.attributes('-topmost',True)
                path=filedialog.askopenfilename(parent=window,title='Choose saved LinkedIn results after saving in Edge',filetypes=[('Web pages','*.html *.htm')])
            finally:
                window.destroy()
            if not path: return ''
        file=Path(path)
        if file.suffix.lower() not in {'.htm','.html'} or file.stat().st_size>32000000: raise ValueError('Invalid HTML')
        posts.update(parse_cards(file.read_text(encoding='utf-8-sig',errors='replace')))
        cli.console.print(f'Found {len(posts)} unique recent posts based on the ages shown in the saved page.')
    else:
        from playwright.sync_api import sync_playwright,Error
        import os
        home=Path(os.getenv('LOCALAPPDATA') or Path.home()/'.local'/'share')/'C2C-Automation'/'Browser'
        home.mkdir(parents=True,exist_ok=True)
        preferred=home/'preferred.txt'
        channels=['msedge','chrome','chromium']
        if preferred.exists():
            saved=preferred.read_text(encoding='ascii').strip()
            if saved in channels: channels=[saved]
        with sync_playwright() as pw:
            for channel in channels:
                try:
                    browser=pw.chromium.launch_persistent_context(
                        user_data_dir=str(home/channel),channel=None if channel=='chromium' else channel,
                        headless=False,chromium_sandbox=True,timeout=20000)
                    break
                except Error: continue
            else:
                cli.console.print('Could not open the saved browser profile. Close any other Option 8 window and retry.')
                return ''
            try:
                preferred.write_text(channel,encoding='ascii')
                page=browser.pages[0] if browser.pages else browser.new_page()
                def results():
                    page.goto(url,wait_until='domcontentloaded')
                    page.wait_for_timeout(1400)
                    return (page.url.startswith('https://www.linkedin.com/search/results/content/')
                            and not page.locator('input[type=password],form[action*="login"] button[type=submit]').first.is_visible())
                if not results():
                    cli.console.print('LinkedIn did not open results. Complete sign-in or verification in the dedicated window if requested.')
                    if cli._ask('Enter to retry search, or q to cancel',default='').strip().lower()=='q': return ''
                    if not results():
                        cli.console.print('Search unavailable. No posts collected.')
                        return ''
                if cli._ask('Check results and expand any truncated posts. Enter to collect or q to cancel',default='').lower()=='q': return ''
                for i in range(5):
                    if not page.url.startswith('https://www.linkedin.com/search/results/content/'): break
                    page.wait_for_timeout(1200)
                    posts.update(parse_cards(page.locator('main, [role=main]').first.evaluate('el => el.outerHTML',timeout=6000)))
                    if len(posts)>=30: break
                    page.mouse.wheel(0,850)
            finally:
                browser.close()
    return '\n---\n'.join(list(posts.values())[:30])

def run(cli,candidate):
    from followup_sender import send_followups
    from outreach_dashboard import refresh
    try:
        text=collect(cli,candidate)
        if text:
            cli.browser_posts=text
            try:
                cli.handle_internship_demo_mode(start=4)
            finally:
                cli.browser_posts=''
        else:
            cli.console.print('No recent cards collected. No sample data substituted. Previous search report unchanged.')
    finally:
        cli.browser_posts=''
    if cli._ask('Sync Gmail replies and review due follow-ups? (y/n)',default='n').lower()=='y':
        send_followups(cli,candidate)
        refresh(cli,candidate)
    if (cli.reports_dir/'latest_report.html').exists(): cli.handle_view_latest_report()
