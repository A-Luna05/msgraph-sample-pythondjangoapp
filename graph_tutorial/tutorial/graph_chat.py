# Copyright (c) Microsoft Corporation.
# Licensed under the MIT License.

"""Graph assistant chat: OpenAI tool calling for calendar + mail (Microsoft Graph).

Requires OPENAI_API_KEY. Optional: OPENAI_MODEL (default gpt-4o-mini).
Mail tools need Mail.ReadBasic or Mail.Read on the app and in oauth_settings.yml scopes.
"""

from __future__ import annotations

import json
import os
from datetime import datetime
from typing import Any

import requests
from dateutil import tz

from tutorial.graph_helper import (
    create_event,
    get_calendar_events,
    get_inbox_messages,
    get_mail_folders,
    get_iana_from_windows,
)

SESSION_API = 'graph_chat_api'
SESSION_UI = 'graph_chat_ui'

TOOLS: list[dict[str, Any]] = [
    {
        'type': 'function',
        'function': {
            'name': 'list_calendar_events',
            'description': (
                'List calendar events in a local time window. '
                'Use start_datetime and end_datetime as local wall time '
                '(e.g. 2026-05-15T00:00:00 and 2026-05-15T23:59:59) without a trailing Z.'
            ),
            'parameters': {
                'type': 'object',
                'properties': {
                    'start_datetime': {
                        'type': 'string',
                        'description': 'Start of range in local ISO-like form.',
                    },
                    'end_datetime': {
                        'type': 'string',
                        'description': 'End of range in local ISO-like form.',
                    },
                },
                'required': ['start_datetime', 'end_datetime'],
            },
        },
    },
    {
        'type': 'function',
        'function': {
            'name': 'create_calendar_event',
            'description': 'Create an event on the user default calendar.',
            'parameters': {
                'type': 'object',
                'properties': {
                    'subject': {'type': 'string'},
                    'start_datetime': {'type': 'string'},
                    'end_datetime': {'type': 'string'},
                    'body': {'type': 'string', 'description': 'Optional plain-text body.'},
                    'attendee_emails': {
                        'type': 'array',
                        'items': {'type': 'string'},
                        'description': 'Optional SMTP addresses.',
                    },
                },
                'required': ['subject', 'start_datetime', 'end_datetime'],
            },
        },
    },
    {
        'type': 'function',
        'function': {
            'name': 'list_mail_folders',
            'description': (
                'List the user Outlook mail folders (Inbox, Sent, etc.) with item counts. '
                'Requires Mail.ReadBasic or Mail.Read.'
            ),
            'parameters': {
                'type': 'object',
                'properties': {
                    'max_folders': {
                        'type': 'integer',
                        'description': 'Max folders to return (default 25).',
                    },
                },
            },
        },
    },
    {
        'type': 'function',
        'function': {
            'name': 'list_inbox_messages',
            'description': (
                'List recent messages from the Inbox (subject, from, time, read flag). '
                'Requires Mail.ReadBasic or Mail.Read.'
            ),
            'parameters': {
                'type': 'object',
                'properties': {
                    'limit': {
                        'type': 'integer',
                        'description': 'Number of messages (default 15, max 50).',
                    },
                },
            },
        },
    },
]


def _system_content(outlook_tz_name: str, iana_tz_name: str) -> str:
    local = tz.gettz(iana_tz_name) or tz.UTC
    now = datetime.now(local)
    return (
        'You are a concise assistant for the signed-in user\'s Microsoft 365 calendar and mailbox. '
        'Use the tools for anything that needs their real calendar or email data. '
        'Politely refuse tasks outside calendar/mail (e.g. files, Teams, arbitrary web search, code execution).\n'
        f'Outlook mailbox time zone: {outlook_tz_name}.\n'
        'For calendar tools, use local date-time strings like 2026-05-14T15:00:00 (no Z suffix).\n'
        'When create_calendar_event returns JSON, the event is only created if you see '
        '"ok": true and an "id" from Microsoft Graph. If you see "error" in the tool output, '
        'the event was not created—say so and show the error. Never claim an event was added '
        'without a successful tool result.\n'
        'If a tool returns a Graph permission error, explain that Mail or Calendar permissions '
        'or re-sign-in may be needed.\n'
        f'Current local date/time: {now.isoformat(timespec="minutes")}.'
    )


def _trim_api(messages: list, max_len: int = 28) -> list:
    if len(messages) <= max_len:
        return messages
    return messages[-max_len:]


def _trim_ui(messages: list, max_len: int = 40) -> list:
    if len(messages) <= max_len:
        return messages
    return messages[-max_len:]


def _run_tool(name: str, arguments: dict, token: str, outlook_tz: str) -> str:
    if name == 'list_calendar_events':
        try:
            raw = get_calendar_events(
                token,
                arguments['start_datetime'],
                arguments['end_datetime'],
                outlook_tz,
            )
        except requests.HTTPError as exc:
            body = exc.response.text if exc.response is not None else str(exc)
            return json.dumps({'error': body})

        rows = raw.get('value') or []
        slim = []
        for ev in rows[:50]:
            org = (ev.get('organizer') or {}).get('emailAddress') or {}
            slim.append({
                'subject': ev.get('subject'),
                'start': (ev.get('start') or {}).get('dateTime'),
                'end': (ev.get('end') or {}).get('dateTime'),
                'organizer': org.get('name') or org.get('address'),
            })
        return json.dumps({'count': len(slim), 'events': slim})

    if name == 'create_calendar_event':
        try:
            subject = arguments['subject']
            start_dt = arguments['start_datetime']
            end_dt = arguments['end_datetime']
        except KeyError as exc:
            return json.dumps({'error': f'Missing required tool argument: {exc!s}'})
        attendees = arguments.get('attendee_emails') or None
        body = arguments.get('body')
        try:
            created = create_event(
                token,
                subject,
                start_dt,
                end_dt,
                attendees=attendees,
                body=body,
                timezone=outlook_tz,
            )
        except requests.HTTPError as exc:
            err_body = exc.response.text if exc.response is not None else str(exc)
            return json.dumps({'ok': False, 'error': err_body})
        if created.get('received_empty_body'):
            return json.dumps({
                'ok': False,
                'error': 'Graph returned an empty body; event may not have been created.',
                'detail': created,
            })
        payload = {
            'ok': True,
            'id': created.get('id'),
            'subject': created.get('subject'),
            'start': (created.get('start') or {}).get('dateTime'),
            'end': (created.get('end') or {}).get('dateTime'),
            'webLink': created.get('webLink'),
        }
        if not payload['id']:
            payload['ok'] = False
            payload['error'] = 'Graph response missing event id; creation uncertain.'
        return json.dumps(payload)

    if name == 'list_mail_folders':
        top = arguments.get('max_folders') or 25
        top = max(1, min(int(top), 50))
        try:
            raw = get_mail_folders(token, top=top)
        except requests.HTTPError as exc:
            body = exc.response.text if exc.response is not None else str(exc)
            return json.dumps({'error': body})
        rows = raw.get('value') or []
        slim = []
        for f in rows:
            slim.append({
                'name': f.get('displayName'),
                'total': f.get('totalItemCount'),
                'unread': f.get('unreadItemCount'),
            })
        return json.dumps({'count': len(slim), 'folders': slim})

    if name == 'list_inbox_messages':
        lim = arguments.get('limit') or 15
        lim = max(1, min(int(lim), 50))
        try:
            raw = get_inbox_messages(token, top=lim)
        except requests.HTTPError as exc:
            body = exc.response.text if exc.response is not None else str(exc)
            return json.dumps({'error': body})
        rows = raw.get('value') or []
        slim = []
        for msg in rows:
            frm = msg.get('from')
            addr = (frm or {}).get('emailAddress') or {}
            slim.append({
                'subject': msg.get('subject'),
                'from': addr.get('name') or addr.get('address'),
                'received': msg.get('receivedDateTime'),
                'is_read': msg.get('isRead'),
            })
        return json.dumps({'count': len(slim), 'messages': slim})

    return json.dumps({'error': f'unknown tool {name!r}'})


def run_graph_chat_turn(
    request,
    user: dict,
    token: str,
    user_message: str,
) -> tuple[list, str | None]:
    key = os.environ.get('OPENAI_API_KEY')
    if not key:
        ui = request.session.get(SESSION_UI) or []
        return ui, 'Set the OPENAI_API_KEY environment variable to use chat.'

    try:
        from openai import OpenAI
    except ImportError as exc:
        ui = request.session.get(SESSION_UI) or []
        return ui, f'Install the openai package: {exc}'

    iana = get_iana_from_windows(user['timeZone'])
    system_msg = {'role': 'system', 'content': _system_content(user['timeZone'], iana)}

    prior = request.session.get(SESSION_API) or []
    api_messages: list = [system_msg] + list(prior)
    api_messages.append({'role': 'user', 'content': user_message})

    client = OpenAI(api_key=key)
    model = os.environ.get('OPENAI_MODEL', 'gpt-4o-mini')
    final: str | None = None
    err: str | None = None

    try:
        for _ in range(10):
            response = client.chat.completions.create(
                model=model,
                messages=api_messages,
                tools=TOOLS,
                tool_choice='auto',
            )
            msg = response.choices[0].message

            assistant_msg: dict[str, Any] = {
                'role': 'assistant',
                'content': msg.content or '',
            }
            if msg.tool_calls:
                assistant_msg['tool_calls'] = [
                    {
                        'id': tc.id,
                        'type': 'function',
                        'function': {
                            'name': tc.function.name,
                            'arguments': tc.function.arguments,
                        },
                    }
                    for tc in msg.tool_calls
                ]
            api_messages.append(assistant_msg)

            if not msg.tool_calls:
                final = msg.content or ''
                break

            for tc in msg.tool_calls:
                try:
                    args = json.loads(tc.function.arguments or '{}')
                except json.JSONDecodeError:
                    args = {}
                out = _run_tool(tc.function.name, args, token, user['timeZone'])
                api_messages.append({
                    'role': 'tool',
                    'tool_call_id': tc.id,
                    'content': out,
                })

        if final is None:
            final = 'I could not finish that request. Try a simpler question about mail or calendar.'
            err = final
    except Exception as exc:
        ui = request.session.get(SESSION_UI) or []
        return ui, str(exc)

    request.session[SESSION_API] = _trim_api(api_messages[1:], max_len=28)

    ui = request.session.get(SESSION_UI) or []
    ui.append({'role': 'user', 'content': user_message})
    ui.append({'role': 'assistant', 'content': final})
    request.session[SESSION_UI] = _trim_ui(ui)

    return ui, err


def clear_chat_history(request) -> None:
    request.session.pop(SESSION_API, None)
    request.session.pop(SESSION_UI, None)
