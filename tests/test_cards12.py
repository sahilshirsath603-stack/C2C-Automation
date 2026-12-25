from browser_posts import parse_cards

def test_listitems():
    card='<div role="listitem" componentkey="update-card-focusX"><p>10h</p><p>Hiring Java Developer on C2C in Dallas, TX. Please contact hiring@example.org</p></div>'
    assert len(list(parse_cards('<main>'+card+card.replace('Dallas','Plano')+'</main>')))==2
