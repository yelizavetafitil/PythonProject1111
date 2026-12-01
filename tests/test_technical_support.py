import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

import app as portal


class TechnicalSupportTests(unittest.TestCase):
    def setUp(self):
        directory = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.enterContext(patch.object(portal, 'DB_PATH', str(directory / 'portal.db')))
        self.enterContext(patch.object(portal, 'NEWS_UPLOAD_DIR', str(directory / 'news')))
        self.enterContext(patch.object(portal, 'sync_all_ad_users_to_default_group', return_value=0))
        self.enterContext(patch.object(portal, 'get_user_ad_groups_by_username', return_value=[]))
        self.enterContext(patch.object(portal, 'MASTER_ADMINS', {'portal-admin'}))
        self.enterContext(patch.dict(portal.app.config, {'TESTING': True}))
        portal.init_db()

    def signed_in(self, login, display=None, **profile):
        client = portal.app.test_client()
        with client.session_transaction() as session:
            session.update(logged_in=True, username=login, display_name=display or login, **profile)
        return client

    def token(self, client):
        client.get(portal.SUPPORT_PATH)
        with client.session_transaction() as session:
            return session['support_csrf']

    def create_ticket(self, client, **fields):
        data = {'csrf_token': self.token(client), 'subject': 'Ошибка доступа',
                'description': 'Приложение показывает ошибку.'}
        response = client.post(portal.SUPPORT_PATH, data={**data, **fields})
        self.assertEqual(response.status_code, 303)

    def test_existing_link_and_news_survive_repeated_initialization(self):
        with closing(portal.get_db_connection()) as db, db:
            old_link = db.execute(
                'INSERT INTO resources (title, url, category, position) VALUES (?, ?, ?, ?)',
                (portal.SUPPORT_TITLE, 'https://help.example.test/software', 'Сервисы', 7),
            ).lastrowid
            db.execute('DELETE FROM portal_news')
            db.execute("""
                INSERT INTO portal_news (title, body, author_username)
                VALUES ('Действующая новость', 'Текст', 'editor')
            """)
        portal.init_db()
        portal.init_db()

        with closing(portal.get_db_connection()) as db:
            resource = db.execute('SELECT title, url FROM resources WHERE id = ?', (old_link,)).fetchone()
            self.assertEqual(tuple(resource), (portal.SOFTWARE_SUPPORT_TITLE, 'https://help.example.test/software'))
            new_links = db.execute('SELECT title FROM resources WHERE url = ?', (portal.SUPPORT_PATH,)).fetchall()
            self.assertEqual([row['title'] for row in new_links], [portal.SUPPORT_TITLE])
            self.assertEqual(db.execute('SELECT title FROM portal_news').fetchone()[0], 'Действующая новость')

    def test_identity_comes_from_session_and_ordinary_users_see_only_their_tickets(self):
        author = self.signed_in('reporter', 'Имя автора',
                                support_department='Отдел проектирования', support_email='reporter@example.test')
        another = self.signed_in('another')
        self.create_ticket(author, author_login='another', author_name='Подмена')
        own = author.get(portal.SUPPORT_PATH)
        self.assertIn('Ошибка доступа', own.get_data(as_text=True))
        self.assertEqual(own.headers['Cache-Control'], 'no-store')
        self.assertNotIn('Ошибка доступа', another.get(portal.SUPPORT_PATH).get_data(as_text=True))
        self.assertEqual(another.get(portal.SUPPORT_PATH + '?view=queue').status_code, 403)
        with closing(portal.get_db_connection()) as db:
            row = db.execute('SELECT * FROM support_tickets').fetchone()
            self.assertEqual((row['author_login'], row['author_name'], row['author_department'], row['author_email']),
                             ('reporter', 'Имя автора', 'Отдел проектирования', 'reporter@example.test'))

    def test_admin_can_delegate_and_staff_can_update_status(self):
        author = self.signed_in('reporter')
        self.create_ticket(author)
        admin = self.signed_in('portal-admin')
        operator = self.signed_in('operator')
        access = portal.SUPPORT_PATH + '/staff'
        update = portal.SUPPORT_PATH + '/1/status'
        self.assertEqual(operator.post(access, data={
            'csrf_token': self.token(operator), 'username': 'operator', 'action': 'grant'
        }).status_code, 403)
        self.assertEqual(author.post(update, data={
            'csrf_token': self.token(author), 'status': 'in_progress'
        }).status_code, 403)
        self.assertEqual(admin.post(access, data={
            'csrf_token': self.token(admin), 'username': 'DOMAIN\\Operator', 'action': 'grant'
        }).status_code, 303)
        self.assertIn('Ошибка доступа', operator.get(portal.SUPPORT_PATH + '?view=queue').get_data(as_text=True))
        self.assertEqual(operator.post(update, data={
            'csrf_token': self.token(operator), 'status': 'in_progress'
        }).status_code, 303)
        self.assertIn('В работе', author.get(portal.SUPPORT_PATH).get_data(as_text=True))
        self.assertEqual(admin.post(access, data={
            'csrf_token': self.token(admin), 'username': 'operator', 'action': 'revoke'
        }).status_code, 303)
        self.assertEqual(operator.get(portal.SUPPORT_PATH + '?view=queue').status_code, 403)

    def test_post_requires_token_and_public_assets_only_serve_design_files(self):
        client = self.signed_in('reporter')
        self.assertEqual(client.post(portal.SUPPORT_PATH, data={'subject': 'Тема', 'description': 'Текст'}).status_code, 403)
        self.assertEqual(client.post(portal.SUPPORT_PATH, data={
            'csrf_token': self.token(client), 'subject': '', 'description': 'Текст'
        }).status_code, 400)
        anonymous = portal.app.test_client()
        self.assertEqual(anonymous.get(portal.SUPPORT_PATH).status_code, 302)
        self.assertEqual(anonymous.get('/assets/database.db').status_code, 404)
        with anonymous.get('/assets/back4.png') as response:
            self.assertEqual(response.status_code, 200)

    def test_home_launcher_uses_the_support_resource_access(self):
        client = self.signed_in('reporter')
        self.assertIn(b'id="supportLauncher"', client.get('/').data)
        with closing(portal.get_db_connection()) as db, db:
            resource_id = db.execute('SELECT id FROM resources WHERE url = ?', (portal.SUPPORT_PATH,)).fetchone()[0]
            group_id = db.execute("INSERT INTO groups (name) VALUES ('Техподдержка тест')").lastrowid
            db.execute('INSERT INTO resource_group_access (resource_id, group_id) VALUES (?, ?)', (resource_id, group_id))
        self.assertNotIn(b'id="supportLauncher"', client.get('/').data)
        self.assertEqual(client.get(portal.SUPPORT_PATH).status_code, 403)

    def test_ad_login_loads_optional_contact_information(self):
        entry = SimpleNamespace(
            distinguishedName=SimpleNamespace(value='CN=Reporter,DC=example'),
            displayName='Имя автора',
            mail=SimpleNamespace(value='reporter@example.test'),
            department=SimpleNamespace(value='Отдел проектирования'),
        )
        directory = Mock(entries=[entry])
        with (portal.app.test_request_context('/login'),
              patch.object(portal, 'Server'),
              patch.object(portal, 'Connection', side_effect=[directory, Mock()]),
              patch.object(portal, 'get_user_ad_groups', return_value=[])):
            self.assertEqual(portal.check_ldap_auth('reporter', 'test-password'), (True, ''))
            self.assertEqual(portal.session['support_department'], 'Отдел проектирования')
            self.assertEqual(portal.session['support_email'], 'reporter@example.test')
            self.assertIn('department', directory.search.call_args.kwargs['attributes'])


if __name__ == '__main__':
    unittest.main()
