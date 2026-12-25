from unittest.mock import Mock,patch
from types import SimpleNamespace
from main import SimpleCLI
from pathlib import Path
from candidate_manager import build_default_demo_candidate
def test_goals(tmp_path):
    cli=Mock(config=Mock(),history_csv=tmp_path/'h.csv')
    cli._select_data_source_interactive.return_value=('manual',Mock(**{'check_availability.return_value':(True,'ok')}))
    cli._read_multiline_input.return_value='Java Developer'
    cli._ask.return_value='y'
    c=build_default_demo_candidate()
    with patch('main.search_and_filter_posts') as filt, patch('resume_customizer.prepare_preview') as resume, patch('followup_sender.send_followups') as follow, patch('reply_only.sync') as sync, patch('outreach_dashboard.refresh'):
        for i in '1234567': SimpleCLI.goal_action(cli,i,c)
        assert [x.kwargs['start'] for x in cli.handle_internship_demo_mode.call_args_list]==[1,4]
        for f in (filt,resume,follow,sync,cli.handle_view_latest_report): f.assert_called_once()
