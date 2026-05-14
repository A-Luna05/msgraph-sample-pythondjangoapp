# Copyright (c) Microsoft Corporation.
# Licensed under the MIT License.

from django.urls import path
from django.views.generic import RedirectView

from . import views

urlpatterns = [
  # /
  path('', views.home, name='home'),
  path('signin', views.sign_in, name='signin'),
  path('signout', views.sign_out, name='signout'),
  path('calendar', views.calendar, name='calendar'),
  path('chat', views.graph_chat, name='graph_chat'),
  path(
      'calendar/chat',
      RedirectView.as_view(pattern_name='graph_chat', query_string=False),
  ),
  path('mail', views.mail, name='mail'),
  path('callback', views.callback, name='callback'),
  path('calendar/new', views.new_event, name='newevent'),
]
