# Copyright (c) Microsoft Corporation.
# Licensed under the MIT License.

import base64
import copy
import yaml
import msal

# Load the oauth_settings.yml file
stream = open('oauth_settings.yml', 'r', encoding='utf8')
settings = yaml.load(stream, yaml.SafeLoader)

def load_cache(request):
    # Check for a token cache in the session
    cache = msal.SerializableTokenCache()
    if request.session.get('token_cache'):
        cache.deserialize(request.session['token_cache'])

    return cache

def save_cache(request, cache):
    # If cache has changed, persist back to session
    if cache.has_state_changed:
        request.session['token_cache'] = cache.serialize()

def get_msal_app(cache=None):
    # Initialize the MSAL confidential client
    auth_app = msal.ConfidentialClientApplication(
        settings['app_id'],
        authority=settings['authority'],
        client_credential=settings['app_secret'],
        token_cache=cache)

    return auth_app

def _unwrap_singleton_sequence(value):
    if isinstance(value, (list, tuple)) and len(value) == 1:
        return value[0]
    return value


def _normalize_auth_flow(flow):
    """Session JSON can deserialize some MSAL fields as one-element lists; MSAL expects strings."""
    normalized = copy.deepcopy(flow)
    for key in ('state', 'nonce'):
        if key in normalized:
            normalized[key] = _unwrap_singleton_sequence(normalized[key])
    return normalized


def _query_params_for_msal(request):
    """Plain dict with string values (avoids QueryDict / duplicate-key surprises)."""
    return {key: request.GET.get(key) for key in request.GET}


# Method to generate a sign-in flow
def get_sign_in_flow():
    auth_app = get_msal_app()

    return auth_app.initiate_auth_code_flow(
        settings['scopes'],
        redirect_uri=settings['redirect'])

# Method to exchange auth code for access token
def get_token_from_code(request):
    cache = load_cache(request)
    auth_app = get_msal_app(cache)

    flow = request.session.get('auth_flow')
    if not flow or not isinstance(flow, dict) or 'state' not in flow:
        return {
            'error': 'no_auth_session',
            'error_description': (
                'The sign-in session was lost before the callback ran. '
                'Use the same host you configured in Entra (e.g. always http://localhost:8000 '
                'or always http://127.0.0.1:8000—not mixed). '
                'Open the app at that URL, click Sign in again, and do not bookmark /callback.'
            ),
        }

    try:
        flow = _normalize_auth_flow(flow)
        query = _query_params_for_msal(request)
        result = auth_app.acquire_token_by_auth_code_flow(flow, query)
    except ValueError as exc:
        return {
            'error': 'invalid_auth_flow',
            'error_description': str(exc),
        }
    finally:
        request.session.pop('auth_flow', None)

    save_cache(request, cache)
    return result

def store_user(request, user):
    time_zone = 'UTC'
    if 'timeZone' in user['mailboxSettings']:
        time_zone = user['mailboxSettings']['timeZone']

    session_user = {
        'is_authenticated': True,
        'name': user['displayName'],
        'email': user['mail'] if (user['mail'] is not None) else user['userPrincipalName'],
        'timeZone': time_zone
    }

    photo = user.get('photo')
    if photo:
        content, mime = photo
        b64 = base64.b64encode(content).decode('ascii')
        session_user['photo'] = f'data:{mime};base64,{b64}'

    request.session['user'] = session_user

def get_token(request):
    cache = load_cache(request)
    auth_app = get_msal_app(cache)

    accounts = auth_app.get_accounts()
    if accounts:
        result = auth_app.acquire_token_silent(
            settings['scopes'],
            account=accounts[0])

        save_cache(request, cache)

        return result['access_token'] if result is not None else None

def remove_user_and_token(request):
    if 'token_cache' in request.session:
        del request.session['token_cache']

    if 'user' in request.session:
        del request.session['user']
