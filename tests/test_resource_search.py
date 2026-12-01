import sqlite3
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import patch

import app as portal


class ResourceSearchTests(unittest.TestCase):
    def setUp(self):
        temp = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch.object(portal, 'DB_PATH', str(Path(temp) / 'search.db')))
        self.enterContext(patch.object(portal, 'get_user_ad_groups_by_username', return_value=[]))
        with closing(sqlite3.connect(portal.DB_PATH)) as db, db:
            db.executescript("""
                CREATE TABLE resources (
                    id INTEGER PRIMARY KEY, title TEXT, desc TEXT, category TEXT,
                    url TEXT, icon TEXT, position INTEGER
                );
                CREATE TABLE groups (id INTEGER PRIMARY KEY, name TEXT);
                CREATE TABLE group_members (group_id INTEGER, username TEXT);
                CREATE TABLE resource_group_access (resource_id INTEGER, group_id INTEGER);
                INSERT INTO resources VALUES
                    (1, 'Учёт прихода', 'Отметки сотрудников', 'Сервисы', 'https://work.example.by/arrival', 'clock', 1),
                    (2, 'Учёт прихода отдела', 'Отметки сотрудников', 'Сервисы', 'https://work.example.by/private', NULL, 2);
                INSERT INTO groups VALUES (1, 'Закрытый раздел');
                INSERT INTO resource_group_access VALUES (2, 1);
            """)
        self.client = portal.app.test_client()

    def log_in(self, username):
        with self.client.session_transaction() as session:
            session['logged_in'] = True
            session['username'] = username

    def search(self, query):
        response = self.client.get('/get_resources', query_string={'search': query})
        self.assertEqual(response.status_code, 200)
        return [resource['id'] for resource in response.get_json()]

    def test_search_matches_words_across_fields_in_any_order(self):
        self.log_in('reader')
        self.assertEqual(self.search('  ARRIVAL  сотрудников    УЧЕТ  '), [1])
        self.assertEqual(self.search('приход  другое'), [])

    def test_search_and_clear_respect_access_for_readers_and_admins(self):
        self.log_in('reader')
        self.assertEqual(self.search('учет'), [1])
        self.assertEqual(self.search('   '), [1])
        self.log_in(next(iter(portal.MASTER_ADMINS)))
        self.assertEqual(self.search('учет'), [1, 2])

    def test_anonymous_search_is_denied(self):
        self.assertEqual(self.client.get('/get_resources?search=учет').status_code, 403)


if __name__ == '__main__':
    unittest.main()
