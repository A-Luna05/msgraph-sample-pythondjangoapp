# Copyright (c) Microsoft Corporation.
# Licensed under the MIT License.

from datetime import datetime, timedelta
import requests
from django.shortcuts import render
from django.http import HttpResponseRedirect
from django.urls import reverse
from dateutil import tz, parser
from tutorial.auth_helper import (get_sign_in_flow, get_token_from_code, store_user,
    remove_user_and_token, get_token)
from tutorial.graph_helper import (
    get_user,
    get_iana_from_windows,
    get_calendar_events,
    create_event,
    get_user_photo,
    get_mail_folders,
    get_inbox_messages,
)
from tutorial.graph_chat import clear_chat_history, run_graph_chat_turn

def initialize_context(request):
    context = {}

    # Check for any errors in the session
    error = request.session.pop('flash_error', None)

    if error is not None:
        context['errors'] = []
        context['errors'].append(error)

    # Check for user in the session
    context['user'] = request.session.get('user', {'is_authenticated': False})
    return context

def home(request):
    context = initialize_context(request)

    return render(request, 'tutorial/home.html', context)

def sign_in(request):
    # Get the sign-in flow
    flow = get_sign_in_flow()
    # Save the expected flow so we can use it in the callback
    request.session['auth_flow'] = flow

    # Redirect to the Azure sign-in page
    return HttpResponseRedirect(flow['auth_uri'])

def callback(request):
    # Make the token request
    result = get_token_from_code(request)

    if 'access_token' not in result:
        request.session['flash_error'] = {
            'message': 'Could not obtain an access token',
            'debug': result.get('error_description') or result.get('error') or str(result),
        }
        return HttpResponseRedirect(reverse('home'))

    #Get the user's profile
    user = get_user(result['access_token'])
    user['photo'] = get_user_photo(result['access_token'])
    # Store user
    store_user(request, user)
    return HttpResponseRedirect(reverse('home'))

def sign_out(request):
    # Clear out the user and token
    remove_user_and_token(request)

    return HttpResponseRedirect(reverse('home'))

def mail(request):
    context = initialize_context(request)
    user = context['user']
    if not user['is_authenticated']:
        return HttpResponseRedirect(reverse('signin'))

    token = get_token(request)
    if not token:
        return HttpResponseRedirect(reverse('signin'))

    context.setdefault('errors', [])
    context['mail_folders'] = {'value': []}
    context['inbox_messages'] = []

    try:
        context['mail_folders'] = get_mail_folders(token)
        inbox = get_inbox_messages(token)
        if inbox and inbox.get('value'):
            for msg in inbox['value']:
                msg['receivedDateTime'] = parser.parse(msg['receivedDateTime'])
            context['inbox_messages'] = inbox['value']
    except requests.HTTPError as exc:
        detail = str(exc)
        if exc.response is not None:
            try:
                payload = exc.response.json()
                err = payload.get('error', {})
                if isinstance(err, dict) and err.get('message'):
                    detail = f"{err.get('code', '')}: {err['message']}".strip(': ')
                else:
                    detail = exc.response.text or detail
            except ValueError:
                detail = exc.response.text or detail
        context['errors'].append({
            'message': (
                'Microsoft Graph refused this mail request (403 almost always means '
                'the token does not include mail scopes, or you need to sign in again).'
            ),
            'debug': (
                f'{detail}\n\n'
                'In Microsoft Entra ID → App registrations → your app → API permissions: '
                'add delegated Microsoft Graph permissions Mail.ReadBasic or Mail.Read, '
                'then Grant admin consent if your tenant requires it. '
                'Match that in oauth_settings.yml under scopes (e.g. mail.readbasic), '
                'then use Sign out here and sign in again.'
            ),
        })

    return render(request, 'tutorial/mail.html', context)


def calendar(request):
    context = initialize_context(request)
    user = context['user']
    if not user['is_authenticated']:
        return HttpResponseRedirect(reverse('signin'))

    # Load the user's time zone
    # Microsoft Graph can return the user's time zone as either
    # a Windows time zone name or an IANA time zone identifier
    # Python datetime requires IANA, so convert Windows to IANA
    time_zone = get_iana_from_windows(user['timeZone'])
    tz_info = tz.gettz(time_zone)

    # Get midnight today in user's time zone
    today = datetime.now(tz_info).replace(
        hour=0,
        minute=0,
        second=0,
        microsecond=0)

    # Sunday-starting week containing "today", then load two full weeks forward.
    # calendarView endDateTime is exclusive; a single Sunday+7 window often misses
    # the following Monday (e.g. chat-created "demo 2") so the table looked empty.
    if today.weekday() != 6:
        start = today - timedelta(days=today.isoweekday())
    else:
        start = today

    end = start + timedelta(days=14)

    token = get_token(request)

    events = get_calendar_events(
        token,
        start.isoformat(timespec='seconds'),
        end.isoformat(timespec='seconds'),
        user['timeZone'])

    if events:
        # Convert the ISO 8601 date times to a datetime object
        # This allows the Django template to format the value nicely
        for event in events['value']:
            event['start']['dateTime'] = parser.parse(event['start']['dateTime'])
            event['end']['dateTime'] = parser.parse(event['end']['dateTime'])

        context['events'] = events['value']

    return render(request, 'tutorial/calendar.html', context)


def graph_chat(request):
    context = initialize_context(request)
    user = context['user']
    if not user['is_authenticated']:
        return HttpResponseRedirect(reverse('signin'))

    token = get_token(request)
    if not token:
        return HttpResponseRedirect(reverse('signin'))

    if request.method == 'POST':
        if request.POST.get('clear'):
            clear_chat_history(request)
            return HttpResponseRedirect(reverse('graph_chat'))
        text = (request.POST.get('message') or '').strip()
        if text:
            ui, chat_err = run_graph_chat_turn(request, user, token, text)
            context['chat_messages'] = ui
            if chat_err:
                context.setdefault('errors', []).append({
                    'message': 'Chat',
                    'debug': chat_err,
                })
        else:
            context['chat_messages'] = request.session.get('graph_chat_ui', [])
    else:
        context['chat_messages'] = request.session.get('graph_chat_ui', [])

    return render(request, 'tutorial/chat.html', context)


def new_event(request):
    context = initialize_context(request)
    user = context['user']
    if not user['is_authenticated']:
        return HttpResponseRedirect(reverse('signin'))

    if request.method == 'POST':
        # Validate the form values
        # Required values
        if (not request.POST['ev-subject']) or \
            (not request.POST['ev-start']) or \
            (not request.POST['ev-end']):
            context['errors'] = [
                {
                    'message': 'Invalid values',
                    'debug': 'The subject, start, and end fields are required.'
                }
            ]
            return render(request, 'tutorial/newevent.html', context)

        attendees = None
        if request.POST['ev-attendees']:
            attendees = request.POST['ev-attendees'].split(';')

        # Create the event
        token = get_token(request)

        create_event(
          token,
          request.POST['ev-subject'],
          request.POST['ev-start'],
          request.POST['ev-end'],
          attendees,
          request.POST['ev-body'],
          user['timeZone'])

        # Redirect back to calendar view
        return HttpResponseRedirect(reverse('calendar'))
    else:
        # Render the form
        return render(request, 'tutorial/newevent.html', context)
