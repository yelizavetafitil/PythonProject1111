import io
import json
import os
import sys
import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

import app as portal


class KadryWidgetTests(unittest.TestCase):
    def setUp(self):
        portal.app.config.update(TESTING=True)
        self.client = portal.app.test_client()
        self.settings = patch.multiple(
            portal,
            KADRY_API_URL='http://kadry.internal:8163',
            KADRY_PORTAL_SHARED_SECRET='s' * 32,
            KADRY_AD_TAB_ATTRIBUTE='employeeID',
        )
        self.settings.start()

    def tearDown(self):
        self.settings.stop()

    def test_anonymous_user_cannot_query_attendance(self):
        with patch.object(portal.urllib_request, 'build_opener') as opener:
            response = self.client.get('/api/attendance/me')
        self.assertEqual(response.status_code, 401)
        opener.assert_not_called()

    def test_portal_uses_its_session_and_ad_employee_id(self):
        with self.client.session_transaction() as current_session:
            current_session['logged_in'] = True
            current_session['username'] = 'ivanov'
        entry = SimpleNamespace(
            employeeID=SimpleNamespace(value='001'),
            displayName=SimpleNamespace(value='Иванов Иван Петрович'),
        )
        directory = MagicMock()
        directory.entries = [entry]
        opener = MagicMock()
        opener.open.return_value.__enter__.return_value = io.BytesIO(
            json.dumps({'state': 'ok', 't_in': '8:00', 'can_leave': '17:02'}).encode()
        )
        with (
            patch.object(portal, 'Server'),
            patch.object(portal, 'Connection', return_value=directory),
            patch.object(portal.urllib_request, 'build_opener', return_value=opener),
        ):
            response = self.client.get('/api/attendance/me')
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.get_json()['can_leave'], '17:02')
        self.assertEqual(response.headers['Cache-Control'], 'no-store')
        upstream_request = opener.open.call_args.args[0]
        self.assertEqual(upstream_request.full_url, 'http://kadry.internal:8163/api/portal/me')
        self.assertEqual(upstream_request.get_header('X-kadry-portal-token'), 's' * 32)
        self.assertEqual(json.loads(upstream_request.data), {
            'tab': '001', 'full_name': 'Иванов Иван Петрович',
        })

    def test_missing_integration_does_not_break_portal(self):
        with self.client.session_transaction() as current_session:
            current_session['logged_in'] = True
            current_session['username'] = 'ivanov'
        with patch.object(portal, 'KADRY_API_URL', ''):
            response = self.client.get('/api/attendance/me')
        self.assertEqual(response.status_code, 503)
        self.assertEqual(response.get_json()['state'], 'unavailable')

    def test_home_page_contains_personal_attendance_widget(self):
        with self.client.session_transaction() as current_session:
            current_session['logged_in'] = True
            current_session['username'] = 'ivanov'
        with patch.object(portal, 'can_manage_resources', return_value=False):
            response = self.client.get('/')
        self.assertEqual(response.status_code, 200)
        self.assertIn('Мой рабочий день'.encode(), response.data)
        self.assertIn(b'/api/attendance/me', response.data)


if __name__ == '__main__':
    unittest.main()
