import pytest
from linkedin_scraper import is_us_location, matches_candidate_role,check_negative_keywords
from job_importer import review_manual_posts

@pytest.mark.parametrize('title,ok',[('QA Automation Engineer',False),('Java SDET',False),('Data Analyst',False),('JavaScript Developer',False),('Java Test Engineer',False),('Lead Java OMS Developer',True),('Java Backend Developer',True)])
def test_role(title,ok):
    assert matches_candidate_role(dict(job_title=title,job_description='Work with Java Developer team'),['Java Developer'])[0]==ok

@pytest.mark.parametrize('location,desc,ok',[('Dallas, TX','India team',True),('Berlin, Germany','USA client',False),('Toronto, Canada','United States customer',False),('Remote','USA client',False),('Remote, USA','QA team in India',True),('Austin, TX','',True),('','Location: Miami, FL',True)])
def test_locations(location,desc,ok):
    assert is_us_location(location,desc)[0]==ok

@pytest.mark.parametrize('desc,ok',[('Java Developer available for immediate placement',False),('Consultants are available',False),('Here is our hot list',False),('We have Java developers on our bench',False),('Hiring Java Developer. No bench sales',True),('No hotlists please. Hiring Java Developer',True),('Hiring Java Developer. C2C / W2',True),('W-2 only',False)])
def test_posts(desc,ok):
    assert check_negative_keywords(dict(job_description=desc,employment_type='C2C'),[])[0]==ok

def test_no_bench_warning():
    rows,_=review_manual_posts('Title: Java Developer\nLocation: Austin, TX\nPosted: 1h\nHiring C2C. No bench sales.')
    assert len(rows)==1
