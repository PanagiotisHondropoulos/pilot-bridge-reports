"""Offline endpoint/credential isolation checks; never touches real credentials."""
import unittest
from report_api import resolve_api, api_cache_directory, STAGING_ROOT, LIVE_ROOT


class ApiProfileTests(unittest.TestCase):
    def test_default_is_live(self):
        profile = resolve_api({})
        self.assertEqual(profile.server, 'live')
        self.assertEqual(profile.root, LIVE_ROOT)
        with self.assertRaisesRegex(ValueError, 'API_KEY is required'):
            profile.require_key()

    def test_default_live_preserves_both_existing_environment_keys(self):
        env = {'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage'}
        before = dict(env)
        profile = resolve_api(env)
        self.assertEqual(profile.root, LIVE_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-live')
        self.assertEqual(env, before)
        self.assertNotIn('synthetic-live', repr(profile))

    def test_live_never_uses_staging_key_as_fallback(self):
        with self.assertRaisesRegex(ValueError, 'API_KEY is required'):
            resolve_api({'API_KEY_NEW': 'synthetic-stage'}).require_key()

    def test_staging_preserves_both_existing_environment_keys(self):
        env = {'RESENSYS_API_SERVER': 'new', 'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage',
               'RESENSYS_API_V3_URL': LIVE_ROOT}
        before = dict(env)
        profile = resolve_api(env)
        self.assertEqual(profile.root, STAGING_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-stage')
        self.assertEqual(env, before)
        self.assertNotIn('synthetic-stage', repr(profile))

    def test_live_remains_explicitly_selectable(self):
        profile = resolve_api({'RESENSYS_API_SERVER': 'old', 'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage'})
        self.assertEqual(profile.root, LIVE_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-live')

    def test_staging_never_uses_live_key_as_fallback(self):
        with self.assertRaisesRegex(ValueError, 'API_KEY_NEW'):
            resolve_api({'RESENSYS_API_SERVER': 'staging', 'API_KEY': 'synthetic-live'}).require_key()

    def test_stored_keys_are_selected_without_mutation(self):
        stored = {'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage', 'API_ROOT_NEW': 'https://example.invalid/staging'}
        before = dict(stored)
        profile = resolve_api({'RESENSYS_API_SERVER': 'staging'}, stored)
        self.assertEqual(profile.root, 'https://example.invalid/staging/api/v3')
        self.assertEqual(profile.key, 'synthetic-stage')
        self.assertEqual(stored, before)

    def test_default_live_uses_stored_live_key_and_ignores_saved_staging_root(self):
        stored = {'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage',
                  'API_ROOT': STAGING_ROOT, 'API_ROOT_NEW': STAGING_ROOT}
        before = dict(stored)
        profile = resolve_api({}, stored)
        self.assertEqual(profile.server, 'live')
        self.assertEqual(profile.root, LIVE_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-live')
        self.assertEqual(stored, before)

    def test_explicit_live_ignores_a_stale_staging_url(self):
        profile = resolve_api({'RESENSYS_API_SERVER': 'live', 'RESENSYS_API_V3_URL': STAGING_ROOT,
                               'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage'})
        self.assertEqual(profile.root, LIVE_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-live')

    def test_explicit_staging_url_still_selects_its_own_key(self):
        profile = resolve_api({'RESENSYS_API_V3_URL': STAGING_ROOT,
                               'API_KEY': 'synthetic-live', 'API_KEY_NEW': 'synthetic-stage'})
        self.assertEqual(profile.root, STAGING_ROOT)
        self.assertEqual(profile.require_key(), 'synthetic-stage')

    def test_measurement_cache_is_separate_for_each_endpoint(self):
        self.assertNotEqual(api_cache_directory('/tmp/cache', LIVE_ROOT), api_cache_directory('/tmp/cache', STAGING_ROOT))
        self.assertEqual(api_cache_directory('/tmp/cache', STAGING_ROOT), api_cache_directory('/tmp/cache', STAGING_ROOT + '/'))

    def test_invalid_selector_and_authentication_header_are_rejected(self):
        for env in ({'RESENSYS_API_SERVER': 'typo'}, {'RESENSYS_API_KEY_HEADER': 'Other'}):
            before = dict(env)
            with self.assertRaises(ValueError):
                resolve_api(env)
            self.assertEqual(env, before)


if __name__ == '__main__':
    unittest.main()
