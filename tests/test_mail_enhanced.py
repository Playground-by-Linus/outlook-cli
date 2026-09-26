"""CLI integration tests for enhanced mail commands: search filters, reply, mark."""

from datetime import datetime, timezone
from unittest.mock import MagicMock, patch

from typer.testing import CliRunner

from outlook_cli.main import app

runner = CliRunner()


# ── Search with filters ──────────────────────────────────────


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_unread_filter(mock_get, mock_account):
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([])

    result = runner.invoke(app, ["mail", "search", "--unread"])
    assert result.exit_code == 0
    inbox.get_messages.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_sender_filter(mock_get, mock_account):
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([])

    result = runner.invoke(app, ["mail", "search", "--from", "alice@example.com"])
    assert result.exit_code == 0
    inbox.get_messages.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.print_mail_table")
@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_filter_sorts_and_trims_unordered_results(mock_get, mock_print, mock_account):
    """Graph rejects $filter combined with $orderby, so a filtered folder
    query comes back in an unspecified order rather than newest-first.
    A message that happens to land outside the requested --limit in
    Graph's internal order must still surface after client-side sorting.
    """
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()

    def make_msg(day):
        msg = MagicMock()
        msg.received = datetime(2026, 7, day, tzinfo=timezone.utc)
        msg.subject = f"day-{day}"
        return msg

    # Deliberately out of chronological order, as an unsorted Graph
    # response would be. The newest (17th) is buried in the middle.
    inbox.get_messages.return_value = iter([make_msg(2), make_msg(17), make_msg(9)])

    result = runner.invoke(app, [
        "mail", "search", "--from", "store@example.com", "--limit", "2",
    ])

    assert result.exit_code == 0

    # Overfetches instead of trusting Graph's order to already be limited.
    _, kwargs = inbox.get_messages.call_args
    assert kwargs["limit"] == 999

    # Trimmed to the requested limit, newest first.
    displayed = mock_print.call_args[0][0]
    assert [m.subject for m in displayed] == ["day-17", "day-9"]


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_date_range_filter(mock_get, mock_account):
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([])

    result = runner.invoke(app, [
        "mail", "search",
        "--start-date", "2025-01-01",
        "--end-date", "2025-02-01",
    ])
    assert result.exit_code == 0
    inbox.get_messages.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_important_filter(mock_get, mock_account):
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([])

    result = runner.invoke(app, ["mail", "search", "--important"])
    assert result.exit_code == 0
    inbox.get_messages.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_has_attachments_filter(mock_get, mock_account):
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([])

    result = runner.invoke(app, ["mail", "search", "--has-attachments"])
    assert result.exit_code == 0
    inbox.get_messages.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_text_with_filters_warns(mock_get, mock_account, mock_message):
    """Text search + filters should warn that filters are ignored."""
    mock_get.return_value = mock_account
    inbox = mock_account.mailbox().inbox_folder()
    inbox.get_messages.return_value = iter([mock_message])

    result = runner.invoke(app, ["mail", "search", "hello", "--unread"])
    assert result.exit_code == 0
    assert "warning" in result.output.lower()


# ── Reply command ─────────────────────────────────────────────


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "reply", "msg-123", "--body", "Thanks"])
    assert result.exit_code == 0
    msg.reply.assert_called_once_with(to_all=False)
    # O365 replies always carry a quoted-thread HTML structure, so the body
    # is always sent as HTML (plain "\n" would otherwise collapse on render).
    assert reply_msg.body_type == "HTML"
    assert reply_msg.body == "<p>Thanks</p>"
    reply_msg.send.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_html(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "reply", "msg-123", "--body", "<p>Thanks</p>"])
    assert result.exit_code == 0
    msg.reply.assert_called_once()
    assert reply_msg.body_type == "HTML"
    assert reply_msg.body == "<p>Thanks</p>"
    reply_msg.send.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_preserves_standard_html_fragments(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    body = '<section><p class="intro">Thanks</p></section>'
    result = runner.invoke(app, ["mail", "reply", "msg-123", "--body", body])

    assert result.exit_code == 0
    assert reply_msg.body == body


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_all(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, [
        "mail", "reply", "msg-123", "--body", "Thanks", "--reply-all",
    ])
    assert result.exit_code == 0
    # O365's Message has no reply_all() method; "reply to all" is
    # msg.reply(to_all=True).
    msg.reply.assert_called_once_with(to_all=True)
    reply_msg.send.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_plain_text_preserves_paragraphs_and_escapes_html(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, [
        "mail", "reply", "msg-123", "--body", "Hello <team>\n\nBest regards,\nA & B",
    ])

    assert result.exit_code == 0
    assert reply_msg.body == "<p>Hello &lt;team&gt;</p><p>Best regards,<br>A &amp; B</p>"
    reply_msg.send.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_draft_saves_html_without_sending(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    msg.sender = "alice@example.com"
    reply_msg = MagicMock()
    reply_msg.save_draft.return_value = True
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, [
        "mail", "reply", "msg-123", "--body", "<strong>Thanks</strong>",
        "--reply-all", "--draft",
    ])

    assert result.exit_code == 0
    msg.reply.assert_called_once_with(to_all=True)
    assert reply_msg.body_type == "HTML"
    assert reply_msg.body == "<strong>Thanks</strong>"
    reply_msg.save_draft.assert_called_once_with()
    reply_msg.send.assert_not_called()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_draft_save_failure_does_not_send(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    reply_msg.save_draft.return_value = False
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, [
        "mail", "reply", "msg-123", "--body", "Thanks", "--draft",
    ])

    assert result.exit_code != 0
    reply_msg.save_draft.assert_called_once_with()
    reply_msg.send.assert_not_called()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_message_not_found(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    mailbox.get_message.return_value = None

    result = runner.invoke(app, ["mail", "reply", "nonexistent", "--body", "Hi"])
    assert result.exit_code != 0


# ── Mark command ──────────────────────────────────────────────


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_mark_read(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "mark", "msg-123"])
    assert result.exit_code == 0
    msg.mark_as_read.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_mark_unread(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "mark", "msg-123", "--unread"])
    assert result.exit_code == 0
    msg.mark_as_unread.assert_called_once()


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_mark_message_not_found(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    mailbox.get_message.return_value = None

    result = runner.invoke(app, ["mail", "mark", "nonexistent"])
    assert result.exit_code != 0


# ── Error handling tests ─────────────────────────────────────


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_invalid_start_date(mock_get, mock_account):
    mock_get.return_value = mock_account
    result = runner.invoke(app, ["mail", "search", "--start-date", "not-a-date"])
    assert result.exit_code != 0


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_search_invalid_end_date(mock_get, mock_account):
    mock_get.return_value = mock_account
    result = runner.invoke(app, ["mail", "search", "--end-date", "bad"])
    assert result.exit_code != 0


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_reply_send_failure(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    reply_msg = MagicMock()
    reply_msg.send.return_value = False
    msg.reply.return_value = reply_msg
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "reply", "msg-123", "--body", "Thanks"])
    assert result.exit_code != 0


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_mark_read_failure(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    msg.mark_as_read.return_value = False
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "mark", "msg-123"])
    assert result.exit_code != 0


@patch("outlook_cli.commands.mail_cmd.get_account")
def test_mark_unread_failure(mock_get):
    account = mock_get.return_value
    mailbox = account.mailbox.return_value
    msg = MagicMock()
    msg.mark_as_unread.return_value = False
    mailbox.get_message.return_value = msg

    result = runner.invoke(app, ["mail", "mark", "msg-123", "--unread"])
    assert result.exit_code != 0
