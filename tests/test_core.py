"""Core behavior tests for arr_finisher."""
import gzip, os, threading, time
import pytest
import arr_finisher as f


@pytest.fixture(autouse=True)
def no_live_mydramalist(monkeypatch):
    """Never scrape the real MyDramaList site from unit tests. `_mdl_get`
    returning None reads as "MDL unreachable", so get_mdl_rating falls through
    to the (stubbed-per-test) kuryana mirrors exactly as before. Tests of the
    direct scraper override this with their own fake response."""
    monkeypatch.setattr(f, "_mdl_get", lambda url: None)


@pytest.fixture(autouse=True)
def no_live_imdb_ratings(monkeypatch, tmp_path):
    """Never download IMDb's ratings file from unit tests, or write it into the
    script directory. An empty in-memory copy reads as "title not in the file",
    so get_imdb_rating falls through to the (stubbed-per-test) OMDb path. Tests
    of the file itself reset _imdb_ratings_blob to None."""
    monkeypatch.setattr(f, "IMDB_RATINGS_PATH", str(tmp_path / ".imdb_ratings.tsv.gz"))
    monkeypatch.setattr(f, "_imdb_ratings_blob", b"")


# ---------- Rating dispatch ----------

class TestRatingDispatch:
    def test_korean_uses_mdl(self, patch_providers):
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        patch_providers["imdb_rating"] = "7.2"
        assert f.get_rating_for_title("tt1", "X", "2025", is_korean=True) == ("7.5", "MDL")

    def test_anime_uses_mal(self, patch_providers):
        patch_providers["mal_rating"] = ("9.3", "MAL")
        patch_providers["imdb_rating"] = "8.0"
        assert f.get_rating_for_title("tt1", "X", "2023", is_anime=True) == ("9.3", "MAL")

    def test_non_korean_non_anime_uses_imdb(self, patch_providers):
        patch_providers["imdb_rating"] = "8.6"
        assert f.get_rating_for_title("tt1", "X", "2019") == ("8.6", "IMDb")

    def test_mdl_fallback_to_imdb_when_none(self, patch_providers):
        patch_providers["mdl_rating"] = None
        patch_providers["imdb_rating"] = "7.0"
        assert f.get_rating_for_title("tt1", "X", "2025", is_korean=True) == ("7.0", "IMDb")

    def test_mal_fallback_to_imdb_when_none(self, patch_providers):
        patch_providers["mal_rating"] = None
        patch_providers["imdb_rating"] = "6.5"
        assert f.get_rating_for_title("tt1", "X", "2023", is_anime=True) == ("6.5", "IMDb")

    def test_anime_precedence_over_korean(self, patch_providers):
        patch_providers["mal_rating"] = ("9.0", "MAL")
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        # When both flags are set, anime should win
        assert f.get_rating_for_title("tt1", "X", "2023", is_korean=True, is_anime=True) == ("9.0", "MAL")


# ---------- Provider-error semantics (no silent fallback to IMDb) ----------

class TestProviderUnavailable:
    """Regression: when MAL/MDL has a transient outage (5xx, timeout) the
    dispatcher must propagate ProviderUnavailable instead of silently
    falling back to IMDb. Otherwise anime gets re-rated as IMDb every time
    Jikan goes down, triggering destructive folder renames — a real bug
    that rebadged 13 anime folders during a Jikan outage."""

    def test_mal_provider_unavailable_propagates(self, monkeypatch):
        def boom(title, year=None, **kw):
            raise f.ProviderUnavailable("Jikan returned 504")
        monkeypatch.setattr(f, "get_mal_rating", boom)
        with pytest.raises(f.ProviderUnavailable):
            f.get_rating_for_title("tt1", "Frieren", "2023", is_anime=True)

    def test_mdl_provider_unavailable_propagates(self, monkeypatch):
        def boom(title, year=None, **kw):
            raise f.ProviderUnavailable("All kuryana mirrors unavailable")
        monkeypatch.setattr(f, "get_mdl_rating", boom)
        with pytest.raises(f.ProviderUnavailable):
            f.get_rating_for_title("tt1", "Reverse", "2026", is_korean=True)

    def test_mal_none_still_falls_back_to_imdb(self, patch_providers):
        # None (legitimate no-match) — fallback is the desired behavior.
        patch_providers["mal_rating"] = None
        patch_providers["imdb_rating"] = "7.0"
        assert f.get_rating_for_title("tt1", "X", "2023", is_anime=True) == ("7.0", "IMDb")

    def test_process_sonarr_keeps_folder_on_provider_outage(self, staging, make_series, patch_providers, monkeypatch, clear_env_vars):
        """End-to-end: anime folder with [MAL X.X] suffix must NOT be renamed
        to [IMDb Y.Y] when Jikan is down."""
        folder = make_series("Some Anime (2024) [MAL 8.5]")
        def boom(title, year=None, **kw):
            raise f.ProviderUnavailable("Jikan returned 504")
        monkeypatch.setattr(f, "get_mal_rating", boom)
        patch_providers["imdb_rating"] = "7.0"   # would-be wrong fallback
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Some Anime (2024)", "Sonarr_Series_Year": "2024",
            "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)
        # Folder must keep its MAL suffix; no IMDb-renamed twin must exist.
        assert os.path.isdir(folder), "Original [MAL] folder must remain"
        assert not os.path.isdir(folder.replace("[MAL 8.5]", "[IMDb 7.0]"))


# ---------- Suffix handling ----------

class TestSuffixStripping:
    def test_strips_imdb(self):
        assert f._strip_rating_suffix("The Boys [IMDb 8.6]") == "The Boys"

    def test_strips_mdl(self):
        assert f._strip_rating_suffix("Reverse (2026) [MDL 7.5]") == "Reverse (2026)"

    def test_strips_mal(self):
        assert f._strip_rating_suffix("Frieren (2023) [MAL 9.3]") == "Frieren (2023)"

    def test_leaves_unrelated_brackets(self):
        assert f._strip_rating_suffix("Show [Season 1]") == "Show [Season 1]"

    def test_empty_input(self):
        assert f._strip_rating_suffix("") == ""


# ---------- Language detection env var short-circuit ----------

class TestLanguageDetection:
    def test_sonarr_korean_env(self, clear_env_vars):
        os.environ["Sonarr_OriginalLanguage"] = "Korean"
        assert f.is_korean_sonarr_series(None) is True

    def test_sonarr_not_korean_env(self, clear_env_vars):
        os.environ["Sonarr_OriginalLanguage"] = "English"
        assert f.is_korean_sonarr_series(None) is False

    def test_radarr_korean_env(self, clear_env_vars):
        os.environ["Radarr_Movie_OriginalLanguage"] = "Korean"
        assert f.is_korean_radarr_movie(None) is True

    def test_sonarr_anime_from_env(self, clear_env_vars):
        os.environ["Sonarr_Series_Type"] = "anime"
        assert f.is_anime_sonarr_series(None) is True

    def test_sonarr_anime_from_path(self, clear_env_vars):
        path = r"D:\Anime\Some Show"
        assert f.is_anime_sonarr_series(None, path=path) is True

    def test_sonarr_nonanime(self, clear_env_vars):
        os.environ["Sonarr_Series_Type"] = "standard"
        assert f.is_anime_sonarr_series(None, path=r"D:\TV Shows\Show") is False


# ---------- Kuryana match-quality filter (#10) ----------

class TestMatchQuality:
    def test_title_similarity(self):
        assert f._title_similarity("Reverse", "Reverse") == 1.0
        assert f._title_similarity("Reverse", "Reverses") > 0.85
        assert f._title_similarity("Reverse", "Something totally different") < 0.5


# ---------- Path matching (#2) ----------

class TestPathMatching:
    def test_normalization_equal(self):
        n = lambda p: os.path.normpath(os.path.normcase(p.replace("/", "\\"))).rstrip("\\")
        assert n("D:/TV Shows/The Boys") == n("D:\\tv shows\\THE BOYS")

    def test_normalization_different_shows(self):
        n = lambda p: os.path.normpath(os.path.normcase(p.replace("/", "\\"))).rstrip("\\")
        assert n("D:\\TV\\The Boys") != n("D:\\TV\\The Boys of Summer")

    def test_trailing_slash_ignored(self):
        n = lambda p: os.path.normpath(os.path.normcase(p.replace("/", "\\"))).rstrip("\\")
        assert n("D:\\TV\\Foo\\") == n("D:\\TV\\Foo")


# ---------- End-to-end Sonarr flow ----------

class TestSonarrProcess:
    def test_korean_series_renamed_with_mdl(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Reverse (2026)")
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Reverse (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder + " [MDL 7.5]")
        assert os.path.isfile(os.path.join(folder + " [MDL 7.5]", "Links", "MyDramaList.lnk"))

    def test_anime_series_gets_mal_rating(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Frieren (2023)")
        patch_providers["mal_rating"] = ("9.3", "MAL")
        os.environ.update({
            "Sonarr_Series_Id": "2", "Sonarr_Series_ImdbId": "tt2",
            "Sonarr_Series_Title": "Frieren (2023)", "Sonarr_Series_Year": "2023",
            "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder + " [MAL 9.3]")
        assert os.path.isfile(os.path.join(folder + " [MAL 9.3]", "Links", "MyAnimeList.lnk"))

    def test_non_korean_non_anime_uses_imdb(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("The Boys (2019)")
        patch_providers["imdb_rating"] = "8.6"
        os.environ.update({
            "Sonarr_Series_Id": "3", "Sonarr_Series_ImdbId": "tt3",
            "Sonarr_Series_Title": "The Boys (2019)", "Sonarr_Series_Year": "2019",
            "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder + " [IMDb 8.6]")
        assert not os.path.isfile(os.path.join(folder + " [IMDb 8.6]", "Links", "MyDramaList.lnk"))
        assert not os.path.isfile(os.path.join(folder + " [IMDb 8.6]", "Links", "MyAnimeList.lnk"))

    def test_rating_na_skips_rename(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Mystery Show (2024)")
        patch_providers["imdb_rating"] = "N/A"
        os.environ.update({
            "Sonarr_Series_Id": "4", "Sonarr_Series_Title": "Mystery Show (2024)",
            "Sonarr_Series_Year": "2024", "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)  # unchanged
        assert not any(d.endswith("N/A]") for d in os.listdir(staging))

    def test_missing_folder_doesnt_create_phantom(self, staging, patch_providers, clear_env_vars):
        bogus = os.path.join(staging, "Ghost Show")
        patch_providers["imdb_rating"] = "7.0"
        os.environ.update({
            "Sonarr_Series_Id": "5", "Sonarr_Series_ImdbId": "tt5",
            "Sonarr_Series_Title": "Ghost Show", "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(bogus)
        assert not os.path.isdir(bogus)

    def test_rollback_on_api_failure(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Rollback Test (2025)")
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        patch_providers["sonarr_put_ok"] = False
        os.environ.update({
            "Sonarr_Series_Id": "6", "Sonarr_Series_ImdbId": "tt6",
            "Sonarr_Series_Title": "Rollback Test (2025)", "Sonarr_Series_Year": "2025",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)
        assert not os.path.isdir(folder + " [MDL 7.5]")

    def test_provider_migration_imdb_to_mdl(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Reverse (2026) [IMDb 7.2]")
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        os.environ.update({
            "Sonarr_Series_Id": "7", "Sonarr_Series_ImdbId": "tt7",
            "Sonarr_Series_Title": "Reverse (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert not os.path.isdir(folder)
        assert os.path.isdir(os.path.join(staging, "Reverse (2026) [MDL 7.5]"))


# ---------- Env-vs-API tiebreaker (no silent MDL/MAL → IMDb demotion) ----------

class TestEnvVsApiTiebreaker:
    """Regression: when Sonarr/Radarr sends a stale OriginalLanguage env var
    (mid-metadata-refresh), the fast env-var path used to silently demote a
    [MDL X.X] folder to [IMDb Y.Y]. The fix consults the service API as a
    tiebreaker when the existing folder suffix contradicts the env-var
    detection — same idea for [MAL X.X] and anime."""

    def test_mdl_suffix_preserved_when_api_says_korean(self, staging, make_series, patch_providers, clear_env_vars):
        # Folder is already labeled [MDL 7.7]; env var lies (says English),
        # API tells the truth (Korean). Defensive check must consult API
        # and keep the show on MDL — NOT demote to IMDb.
        folder = make_series("Gold Land (2026) [MDL 7.7]")
        patch_providers["mdl_rating"]      = ("7.6", "MDL")
        patch_providers["imdb_rating"]     = "7.7"      # would be the wrong demotion target
        patch_providers["api_says_korean"] = True       # ← API tiebreaker says Korean
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Gold Land (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "English",       # ← stale, wrong env var
        })
        f.process_sonarr(folder)
        assert not os.path.isdir(folder)                            # renamed
        assert os.path.isdir(os.path.join(staging, "Gold Land (2026) [MDL 7.6]"))
        assert not os.path.isdir(os.path.join(staging, "Gold Land (2026) [IMDb 7.7]"))

    def test_mal_suffix_preserved_when_api_says_anime(self, staging, make_series, patch_providers, clear_env_vars):
        folder = make_series("Frieren (2023) [MAL 9.3]")
        patch_providers["mal_rating"]     = ("9.2", "MAL")
        patch_providers["imdb_rating"]    = "8.5"
        patch_providers["api_says_anime"] = True        # ← API tiebreaker says anime
        os.environ.update({
            "Sonarr_Series_Id": "2", "Sonarr_Series_ImdbId": "tt2",
            "Sonarr_Series_Title": "Frieren (2023)", "Sonarr_Series_Year": "2023",
            "Sonarr_Series_Type": "standard",           # ← stale, wrong env var
        })
        f.process_sonarr(folder)
        assert not os.path.isdir(folder)
        assert os.path.isdir(os.path.join(staging, "Frieren (2023) [MAL 9.2]"))
        assert not os.path.isdir(os.path.join(staging, "Frieren (2023) [IMDb 8.5]"))

    def test_tiebreaker_does_not_fire_without_prior_suffix(self, staging, make_series, patch_providers, clear_env_vars, monkeypatch):
        # No [MDL]/[MAL] suffix yet: the tiebreaker has no prior evidence to
        # disagree with, so it must NOT fire (would be a wasted API call).
        # We assert this by tracking whether force_api=True was ever used.
        folder = make_series("Some Show (2024)")
        force_api_calls = {"n": 0}
        orig_is_korean = f.is_korean_sonarr_series
        orig_is_anime  = f.is_anime_sonarr_series
        def spy_is_korean(series_id, force_api=False):
            if force_api: force_api_calls["n"] += 1
            return orig_is_korean(series_id, force_api=force_api)
        def spy_is_anime(series_id, path=None, force_api=False):
            if force_api: force_api_calls["n"] += 1
            return orig_is_anime(series_id, path=path, force_api=force_api)
        monkeypatch.setattr(f, "is_korean_sonarr_series", spy_is_korean)
        monkeypatch.setattr(f, "is_anime_sonarr_series",  spy_is_anime)
        patch_providers["imdb_rating"] = "8.0"
        os.environ.update({
            "Sonarr_Series_Id": "3", "Sonarr_Series_ImdbId": "tt3",
            "Sonarr_Series_Title": "Some Show (2024)", "Sonarr_Series_Year": "2024",
            "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        assert force_api_calls["n"] == 0, (
            f"Tiebreaker called force_api={force_api_calls['n']} times on a "
            "folder with no prior MDL/MAL suffix — should not have fired."
        )
        assert os.path.isdir(os.path.join(staging, "Some Show (2024) [IMDb 8.0]"))

    def test_tiebreaker_respects_api_disagreement(self, staging, make_series, patch_providers, clear_env_vars):
        # Folder is [MDL 7.0] but API also says non-Korean (e.g. user re-tagged
        # the show in Sonarr). The tiebreaker should NOT override — the
        # demotion to IMDb is intentional.
        folder = make_series("Mislabeled (2024) [MDL 7.0]")
        patch_providers["imdb_rating"]     = "6.5"
        patch_providers["api_says_korean"] = False      # ← API agrees: NOT Korean
        os.environ.update({
            "Sonarr_Series_Id": "4", "Sonarr_Series_ImdbId": "tt4",
            "Sonarr_Series_Title": "Mislabeled (2024)", "Sonarr_Series_Year": "2024",
            "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        # Folder was correctly re-rated as IMDb.
        assert os.path.isdir(os.path.join(staging, "Mislabeled (2024) [IMDb 6.5]"))


# ---------- Direct-link shortcuts (MDL + MAL use show page, not search) ----------

class TestDirectLinks:
    def test_mdl_shortcut_uses_direct_url_when_cached(self, staging, make_series, patch_providers, monkeypatch):
        folder = make_series("Reverse (2026)")
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        # Simulate get_mdl_rating having cached a direct URL
        f._mdl_url_cache[(("reverse"), "2026")] = "https://mydramalist.com/773635-reverse"
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Reverse (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)

        # Read the MyDramaList.lnk back and assert its args reference the direct URL
        import win32com.client, pythoncom
        pythoncom.CoInitialize()
        try:
            lnk = win32com.client.Dispatch("WScript.Shell").CreateShortcut(
                os.path.join(folder + " [MDL 7.5]", "Links", "MyDramaList.lnk"))
            assert "773635-reverse" in lnk.Arguments
            assert "search" not in lnk.Arguments.lower()
        finally:
            pythoncom.CoUninitialize()
            f._mdl_url_cache.clear()

    def test_mal_shortcut_uses_direct_url_when_cached(self, staging, make_series, patch_providers):
        folder = make_series("Frieren (2023)")
        patch_providers["mal_rating"] = ("9.3", "MAL")
        f._mal_url_cache[(("frieren"), "2023")] = "https://myanimelist.net/anime/52991/Sousou_no_Frieren"
        os.environ.update({
            "Sonarr_Series_Id": "2", "Sonarr_Series_ImdbId": "tt2",
            "Sonarr_Series_Title": "Frieren (2023)", "Sonarr_Series_Year": "2023",
            "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)

        import win32com.client, pythoncom
        pythoncom.CoInitialize()
        try:
            lnk = win32com.client.Dispatch("WScript.Shell").CreateShortcut(
                os.path.join(folder + " [MAL 9.3]", "Links", "MyAnimeList.lnk"))
            assert "/anime/52991/" in lnk.Arguments
            assert "search" not in lnk.Arguments.lower()
        finally:
            pythoncom.CoUninitialize()
            f._mal_url_cache.clear()

    def test_watch_trackers_replace_tvtime_for_anime_without_imdb(
            self, staging, make_series, patch_providers, monkeypatch):
        folder = make_series("Above Myriads (2026)")
        shortcuts = {}
        monkeypatch.setattr(
            f, "_write_lnk",
            lambda path, target, name: shortcuts.__setitem__(os.path.basename(path), target))
        os.environ.update({
            "Sonarr_Series_Id": "778", "Sonarr_Series_ImdbId": "",
            "Sonarr_Series_TvdbId": "479068",
            "Sonarr_Series_Title": "Above Myriads (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)

        assert "TVTime.lnk" not in shortcuts
        assert "MyAnimeList.lnk" in shortcuts
        assert shortcuts["Trakt.lnk"] == (
            "https://app.trakt.tv/search?query=Above%20Myriads%202026")
        assert shortcuts["Simkl.lnk"] == (
            "https://simkl.com/search/?type=anime&q=Above%20Myriads%202026")

    def _read_twitter_link(self, folder_with_suffix):
        import win32com.client, pythoncom
        pythoncom.CoInitialize()
        try:
            lnk = win32com.client.Dispatch("WScript.Shell").CreateShortcut(
                os.path.join(folder_with_suffix, "Links", "Twitter.lnk"))
            return lnk.TargetPath, lnk.Arguments
        finally:
            pythoncom.CoUninitialize()

    def _read_twitter_raw_args(self, folder_with_suffix):
        return self._read_twitter_link(folder_with_suffix)[1]

    def _read_twitter_args(self, folder_with_suffix):
        from urllib.parse import unquote
        return unquote(self._read_twitter_raw_args(folder_with_suffix))

    def test_twitter_uses_sonarr_alt_titles(self, staging, make_series, patch_providers):
        """Primary source: Sonarr's series-wide alternate titles. When present,
        they're used and the Jikan romaji fallback is NOT consulted."""
        folder = make_series("Daemons of the Shadow Realm (2026)")
        patch_providers["mal_rating"] = ("7.9", "MAL")
        patch_providers["sonarr_alt_titles"] = ["Yomi no Tsugai", "Espíritus del Inframundo"]
        # Seed a DIFFERENT Jikan title — it must be ignored because Sonarr has alts.
        f._mal_title_cache[("daemons of the shadow realm", "2026")] = "SHOULD_NOT_APPEAR"
        os.environ.update({
            "Sonarr_Series_Id": "2", "Sonarr_Series_ImdbId": "tt2",
            "Sonarr_Series_Title": "Daemons of the Shadow Realm (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        try:
            f.process_sonarr(folder)
            args = self._read_twitter_args(folder + " [MAL 7.9]")
            assert '"Daemons of the Shadow Realm"' in args and "#DaemonsoftheShadowRealm" in args
            assert '"Yomi no Tsugai"' in args and "#YominoTsugai" in args
            assert '"Espíritus del Inframundo"' in args
            assert "SHOULD_NOT_APPEAR" not in args  # Jikan fallback not used
            assert " OR " in args and "lang:" in args
        finally:
            f._mal_title_cache.clear()

    def test_twitter_falls_back_to_jikan_when_no_sonarr_alts(self, staging, make_series, patch_providers):
        """Fallback source: when Sonarr has no series-wide alt titles, use the
        Jikan romaji title cached during the rating lookup."""
        folder = make_series("Daemons of the Shadow Realm (2026)")
        patch_providers["mal_rating"] = ("7.9", "MAL")
        patch_providers["sonarr_alt_titles"] = []  # Sonarr has none
        f._mal_title_cache[("daemons of the shadow realm", "2026")] = "Yomi no Tsugai"
        os.environ.update({
            "Sonarr_Series_Id": "2", "Sonarr_Series_ImdbId": "tt2",
            "Sonarr_Series_Title": "Daemons of the Shadow Realm (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        try:
            f.process_sonarr(folder)
            args = self._read_twitter_args(folder + " [MAL 7.9]")
            assert "#YominoTsugai" in args and '"Yomi no Tsugai"' in args
            assert " OR " in args and "lang:" in args
        finally:
            f._mal_title_cache.clear()

    def test_twitter_imdb_fallback_normalizes_circumflex(self, staging, make_series, patch_providers):
        """When Sonarr has no alt title, IMDb's 'Original title' is used — with
        its circumflex long-vowel romanization expanded to the plain wapuro form
        (no circumflex in the search)."""
        folder = make_series("Ghost Anime (2026)")
        patch_providers["mal_rating"] = ("8.5", "MAL")
        patch_providers["sonarr_alt_titles"] = []                  # Sonarr miss
        patch_providers["imdb_original_title"] = "Kôkaku Kidôtai"  # IMDb circumflex
        os.environ.update({
            "Sonarr_Series_Id": "9", "Sonarr_Series_ImdbId": "tt9",
            "Sonarr_Series_Title": "Ghost Anime (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)
        args = self._read_twitter_args(folder + " [MAL 8.5]")
        assert '"Koukaku Kidoutai"' in args and "#KoukakuKidoutai" in args
        assert "ô" not in args and "Kôkaku" not in args           # no circumflex

    def test_twitter_prefers_sonarr_over_imdb(self, staging, make_series, patch_providers):
        """IMDb is a fallback, not a union: when Sonarr has the alt title, IMDb's
        circumflex variant is NOT added (user wants the clean Sonarr form only)."""
        folder = make_series("Ghost in the Shell (2026)")
        patch_providers["mal_rating"] = ("7.4", "MAL")
        patch_providers["sonarr_alt_titles"] = ["Koukaku Kidoutai"]   # clean form
        patch_providers["imdb_original_title"] = "Kôkaku Kidôtai"     # must be ignored
        os.environ.update({
            "Sonarr_Series_Id": "8", "Sonarr_Series_ImdbId": "tt8",
            "Sonarr_Series_Title": "Ghost in the Shell (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)
        args = self._read_twitter_args(folder + " [MAL 7.4]")
        assert '"Koukaku Kidoutai"' in args
        assert "ô" not in args and "Kôkaku" not in args           # IMDb variant absent

    def test_twitter_non_anime_single_title_unchanged(self, staging, make_series, patch_providers):
        """Regression guard: a non-anime folder gets the plain single-title query,
        with NO alt titles / IMDb / Jikan lookup mixed in."""
        folder = make_series("Regular Show (2020)")
        patch_providers["imdb_rating"] = "8.4"
        # These must never surface for non-anime, even if the stubs return them.
        patch_providers["sonarr_alt_titles"] = ["SHOULD_NOT_APPEAR"]
        patch_providers["imdb_original_title"] = "ALSO_NOT_APPEAR"
        os.environ.update({
            "Sonarr_Series_Id": "5", "Sonarr_Series_ImdbId": "tt5",
            "Sonarr_Series_Title": "Regular Show (2020)", "Sonarr_Series_Year": "2020",
        })
        f.process_sonarr(folder)
        args = self._read_twitter_args(folder + " [IMDb 8.4]")
        assert '(#RegularShow OR "Regular Show") lang:' in args
        assert "SHOULD_NOT_APPEAR" not in args and "ALSO_NOT_APPEAR" not in args

    def test_twitter_query_length_capped(self, staging, make_series, patch_providers):
        """An alias-rich anime must not overflow WScript's ~1023-char limit
        — trailing terms are dropped and the query stays well-formed."""
        from urllib.parse import unquote
        folder = make_series("Overloaded Anime (2026)")
        patch_providers["mal_rating"] = ("8.0", "MAL")
        # 20 long CJK titles — each URL-encodes to ~9 chars/char, way over the cap.
        patch_providers["sonarr_alt_titles"] = [f"とても長いタイトルその{i}番目のシリーズの名前" for i in range(20)]
        os.environ.update({
            "Sonarr_Series_Id": "7", "Sonarr_Series_ImdbId": "tt7",
            "Sonarr_Series_Title": "Overloaded Anime (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })
        f.process_sonarr(folder)
        raw = self._read_twitter_raw_args(folder + " [MAL 8.0]")
        assert len(raw) <= 1023
        dec = unquote(raw)
        assert dec.count("(") == dec.count(")")           # not severed mid-clause
        assert '"Overloaded Anime"' in dec                 # primary title kept
        assert dec.rstrip('"').endswith(f"lang:{f.SEARCH_LANGUAGE}")  # filter intact

    def test_twitter_long_title_uses_rundll32_without_dropping_terms(
            self, staging, make_series, patch_providers):
        """Long queries must bypass explorer.exe and retain both forms of every
        title instead of dropping the final alternate-title phrase."""
        from urllib.parse import unquote
        folder = make_series(
            "The Exiled Heavy Knight Knows How to Game the System (2026)")
        patch_providers["mal_rating"] = ("6.9", "MAL")
        patch_providers["sonarr_alt_titles"] = [
            "Tsuihou sareta Tensei Juukishi wa Game Chishiki de Musou suru"]
        os.environ.update({
            "Sonarr_Series_Id": "10", "Sonarr_Series_ImdbId": "tt10",
            "Sonarr_Series_Title":
                "The Exiled Heavy Knight Knows How to Game the System (2026)",
            "Sonarr_Series_Year": "2026", "Sonarr_Series_Type": "anime",
        })

        f.process_sonarr(folder)
        target, raw = self._read_twitter_link(folder + " [MAL 6.9]")
        assert os.path.basename(target).lower() == "rundll32.exe"
        assert raw.startswith('url.dll,FileProtocolHandler "https://x.com/search?q=')
        assert len(raw) <= 1023
        args = unquote(raw)
        assert args.count("(") == args.count(")")
        assert '"The Exiled Heavy Knight Knows How to Game the System"' in args
        assert "#TsuihousaretaTenseiJuukishiwaGameChishikideMusousuru" in args
        assert '"Tsuihou sareta Tensei Juukishi wa Game Chishiki de Musou suru"' in args
        assert args.rstrip('"').endswith(f"lang:{f.SEARCH_LANGUAGE}")

    def test_falls_back_to_search_when_uncached(self, staging, make_series, patch_providers):
        folder = make_series("Unknown Korean (2025)")
        patch_providers["mdl_rating"] = ("7.0", "MDL")
        # Deliberately no cache entry
        f._mdl_url_cache.clear()
        os.environ.update({
            "Sonarr_Series_Id": "3", "Sonarr_Series_ImdbId": "tt3",
            "Sonarr_Series_Title": "Unknown Korean (2025)", "Sonarr_Series_Year": "2025",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)

        import win32com.client, pythoncom
        pythoncom.CoInitialize()
        try:
            lnk = win32com.client.Dispatch("WScript.Shell").CreateShortcut(
                os.path.join(folder + " [MDL 7.0]", "Links", "MyDramaList.lnk"))
            # Falls back to search URL — should include 'search?'
            assert "search?" in lnk.Arguments
        finally:
            pythoncom.CoUninitialize()


# ---------- Trakt / Simkl direct-link resolution ----------

class TestTrackerDirectLinks:
    class Response:
        status_code = 200

        def __init__(self, data):
            self.data = data

        def json(self):
            return self.data

    def test_trakt_tvdb_resolves_exact_show_page(self, monkeypatch):
        response = self.Response([{
            "type": "show",
            "show": {"ids": {"slug": "above-myriads", "tvdb": 479068}},
        }])
        monkeypatch.setattr(f, "TRAKT_CLIENT_ID", "public-client-id")
        monkeypatch.setattr(f, "http", lambda: type("Http", (), {"get": lambda *a, **k: response})())
        assert f.get_trakt_web_url(
            "sonarr", "479068", "Above Myriads (2026)", "2026"
        ) == "https://app.trakt.tv/shows/above-myriads"

    def test_simkl_prefers_exact_anime_page(self, monkeypatch):
        response = self.Response([
            {"type": "show", "ids": {"simkl": 1}},
            {"type": "anime", "ids": {"simkl": 3152182}},
        ])
        monkeypatch.setattr(f, "SIMKL_CLIENT_ID", "public-client-id")
        monkeypatch.setattr(f, "http", lambda: type("Http", (), {"get": lambda *a, **k: response})())
        assert f.get_simkl_web_url(
            "sonarr", "479068", "Above Myriads (2026)", "2026", is_anime=True
        ) == "https://simkl.com/anime/3152182/"

    def test_missing_client_ids_use_typed_search(self, monkeypatch):
        monkeypatch.setattr(f, "TRAKT_CLIENT_ID", "")
        monkeypatch.setattr(f, "SIMKL_CLIENT_ID", "")
        assert f.get_trakt_web_url(
            "radarr", "27205", "Inception (2010)", "2010"
        ) == "https://app.trakt.tv/search?query=Inception%202010"
        assert f.get_simkl_web_url(
            "radarr", "27205", "Inception (2010)", "2010"
        ) == "https://simkl.com/search/?type=movies&q=Inception%202010"


class TestRetiredTVTimeMigration:
    def test_normal_run_removes_retired_shortcut(
            self, tmp_path, patch_providers, monkeypatch):
        folder = tmp_path / "Show (2026)"
        links = folder / "Links"
        links.mkdir(parents=True)
        retired = links / "TVTime.lnk"
        retired.write_text("old")
        monkeypatch.setattr(f, "_write_lnk", lambda *a, **k: None)

        f.create_shortcuts("sonarr", str(folder), "", "123", "Show (2026)", year="2026")

        assert not retired.exists()

    def test_dry_run_keeps_retired_shortcut(
            self, tmp_path, patch_providers, monkeypatch):
        folder = tmp_path / "Show (2026)"
        links = folder / "Links"
        links.mkdir(parents=True)
        retired = links / "TVTime.lnk"
        retired.write_text("old")
        monkeypatch.setattr(f, "DRY_RUN", True)
        monkeypatch.setattr(f, "_write_lnk", lambda *a, **k: None)

        f.create_shortcuts("sonarr", str(folder), "", "123", "Show (2026)", year="2026")

        assert retired.exists()

    def test_existing_tracker_shortcuts_do_not_repeat_api_lookups(
            self, tmp_path, patch_providers, monkeypatch):
        folder = tmp_path / "Show (2026)"
        links = folder / "Links"
        links.mkdir(parents=True)
        (links / "Trakt.lnk").write_text("existing")
        (links / "Simkl.lnk").write_text("existing")
        called = []
        monkeypatch.setattr(f, "get_trakt_web_url", lambda *a, **k: called.append("trakt"))
        monkeypatch.setattr(f, "get_simkl_web_url", lambda *a, **k: called.append("simkl"))
        for flag in (
                "ENABLE_SHORTCUT_IMDB", "ENABLE_SHORTCUT_PARENTAL",
                "ENABLE_SHORTCUT_LETTERBOXD", "ENABLE_SHORTCUT_TWITTER",
                "ENABLE_SHORTCUT_SUBTITLES", "ENABLE_SHORTCUT_MYDRAMALIST",
                "ENABLE_SHORTCUT_MYANIMELIST"):
            monkeypatch.setattr(f, flag, False)

        f.create_shortcuts("sonarr", str(folder), "", "123", "Show (2026)", year="2026")

        assert called == []


# ---------- Sonarr series-wide alternate titles (Twitter search source) ----------

class TestSeriesWideAltTitles:
    def test_keeps_series_wide_drops_scene_names(self):
        # Real-ish Sonarr shape: series-wide entries (seasonNumber/sceneSeasonNumber
        # -1 or absent) are kept; per-season scene names are dropped.
        series = {"title": "My Hero Academia", "alternateTitles": [
            {"title": "Boku no Hero Academia", "sceneSeasonNumber": -1},
            {"title": "My Hero Academia S4", "sceneSeasonNumber": 4},
            {"title": "Boku no Hero Academia S3", "sceneSeasonNumber": 3},
        ]}
        assert f._series_wide_alt_titles(series) == ["Boku no Hero Academia"]

    def test_excludes_main_title_and_dedupes(self):
        series = {"title": "Bleach", "alternateTitles": [
            {"title": "Bleach", "seasonNumber": -1},          # == main -> drop
            {"title": "BLEACH", "seasonNumber": -1},          # dup (casefold) -> drop
            {"title": "Bleach TYBW", "seasonNumber": -1},
        ]}
        assert f._series_wide_alt_titles(series) == ["Bleach TYBW"]

    def test_keeps_localized_and_romaji_together(self):
        series = {"title": "Daemons of the Shadow Realm", "alternateTitles": [
            {"title": "Yomi no Tsugai", "sceneSeasonNumber": -1},
            {"title": "Espíritus del Inframundo", "sceneSeasonNumber": -1},
        ]}
        assert f._series_wide_alt_titles(series) == ["Yomi no Tsugai", "Espíritus del Inframundo"]

    def test_empty_and_missing(self):
        assert f._series_wide_alt_titles(None) == []
        assert f._series_wide_alt_titles({"title": "X"}) == []
        assert f._series_wide_alt_titles({"title": "X", "alternateTitles": []}) == []


class TestAnimeAltTitles:
    def test_sonarr_present_imdb_not_consulted(self, monkeypatch):
        called = []
        monkeypatch.setattr(f, "get_imdb_original_title",
                            lambda imdb_id: (called.append(imdb_id), "Sôsô no Furîren")[1])
        out = f._anime_alt_titles(["Sousou no Frieren"], "tt1")
        assert out == ["Sousou no Frieren"]        # IMDb variant NOT added
        assert called == []                        # and not even fetched

    def test_imdb_used_when_sonarr_empty(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_original_title", lambda imdb_id: "Yomi no Tsugai")
        assert f._anime_alt_titles([], "tt1") == ["Yomi no Tsugai"]

    def test_sonarr_deduped_case_insensitive(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_original_title", lambda imdb_id: "x")
        out = f._anime_alt_titles(["Bleach", "BLEACH", "Bleach TYBW"], "tt1")
        assert out == ["Bleach", "Bleach TYBW"]

    def test_empty_when_neither(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_original_title", lambda imdb_id: "")
        assert f._anime_alt_titles([], "tt1") == []
        assert f._anime_alt_titles(None, "") == []


class TestNormalizeRomaji:
    def test_expands_circumflex_long_vowels(self):
        assert f._normalize_romaji("Sôsô no Furîren") == "Sousou no Furiiren"
        assert f._normalize_romaji("Kôkaku Kidôtai") == "Koukaku Kidoutai"

    def test_leaves_plain_and_non_circumflex_accents(self):
        assert f._normalize_romaji("Sousou no Frieren") == "Sousou no Frieren"
        assert f._normalize_romaji("Espíritus del Inframundo") == "Espíritus del Inframundo"
        assert f._normalize_romaji("") == ""


# ---------- Dry-run mode (#6) ----------

class TestDryRun:
    def test_dry_run_doesnt_rename(self, staging, make_series, patch_providers, clear_env_vars, monkeypatch):
        folder = make_series("Reverse (2026)")
        monkeypatch.setattr(f, "DRY_RUN", True)
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Reverse (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)                      # original still there
        assert not os.path.isdir(folder + " [MDL 7.5]")   # renamed path NOT created


# ---------- --roots CLI parsing (regression for the rsplit fix) ----------

class TestRootsParsing:
    def test_windows_drive_letter_in_path(self):
        # 'D:\TV Shows:sonarr' has TWO colons — must rsplit so service is `sonarr`.
        result = f._parse_roots_arg([r"D:\TV Shows:sonarr"])
        assert result == [(r"D:\TV Shows", "sonarr")]

    def test_multiple_entries(self):
        result = f._parse_roots_arg([r"D:\TV:sonarr", r"E:\Movies:radarr"])
        assert result == [(r"D:\TV", "sonarr"), (r"E:\Movies", "radarr")]

    def test_unknown_service_rejected(self):
        with pytest.raises(ValueError):
            f._parse_roots_arg([r"D:\Foo:notaservice"])

    def test_missing_colon_rejected(self):
        with pytest.raises(ValueError):
            f._parse_roots_arg([r"D:\Foo"])


# ---------- rename_folder merge: must NOT delete conflicting items ----------

class TestRenameMerge:
    def test_merge_with_conflict_leaves_source(self, staging):
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        # Same filename exists in BOTH — must not be silently destroyed.
        open(os.path.join(old, "ep1.mkv"), "wb").write(b"old-content-keep-me")
        open(os.path.join(new, "ep1.mkv"), "wb").write(b"new-content")
        # And a non-conflicting file that should successfully move.
        open(os.path.join(old, "ep2.mkv"), "wb").write(b"unique")

        f.rename_folder(old, "8.0", "IMDb")

        # The conflicting file in the SOURCE must still exist (not deleted).
        assert os.path.isfile(os.path.join(old, "ep1.mkv"))
        # The unique file moved successfully.
        assert os.path.isfile(os.path.join(new, "ep2.mkv"))
        # The destination still has its original ep1.mkv (we didn't overwrite).
        with open(os.path.join(new, "ep1.mkv"), "rb") as fh:
            assert fh.read() == b"new-content"

    def test_merge_clean_removes_source(self, staging):
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        open(os.path.join(old, "ep1.mkv"), "wb").write(b"moves-cleanly")

        f.rename_folder(old, "8.0", "IMDb")

        assert not os.path.isdir(old)
        assert os.path.isfile(os.path.join(new, "ep1.mkv"))

    def test_merge_discards_generated_artifacts_from_source(self, staging):
        # Regression: a webhook-2 race that re-creates the source folder with
        # only folder.jpg used to leave an orphan folder behind ("Merge
        # incomplete: 1 item(s) remain") because the merge refused to delete
        # the conflicting copy. folder.jpg / folder.ico / desktop.ini are
        # arr_finisher-generated; dest's copy is current → safe to discard.
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        # Source has only generated artifacts (mimics Sonarr re-creating the
        # path between webhooks for a metadata write).
        open(os.path.join(old, "folder.jpg"), "wb").write(b"stale-poster")
        open(os.path.join(old, "folder.ico"), "wb").write(b"stale-icon")
        open(os.path.join(old, "desktop.ini"), "wb").write(b"stale-ini")
        # Dest already has live copies.
        open(os.path.join(new, "folder.jpg"), "wb").write(b"current-poster")
        open(os.path.join(new, "folder.ico"), "wb").write(b"current-icon")
        open(os.path.join(new, "desktop.ini"), "wb").write(b"current-ini")

        f.rename_folder(old, "8.0", "IMDb")

        # Source folder cleaned up — no orphan left behind.
        assert not os.path.isdir(old), "Source orphan should be removed"
        # Dest's live copies untouched.
        with open(os.path.join(new, "folder.jpg"), "rb") as fh:
            assert fh.read() == b"current-poster"

    def test_merge_discards_generated_keeps_user_data(self, staging):
        # Source has both a generated artifact (conflicts) AND user data
        # (no conflict). Artifact gets discarded, user data moves, source
        # folder cleaned up.
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        open(os.path.join(old, "folder.jpg"), "wb").write(b"stale-poster")
        open(os.path.join(old, "S01E02.mkv"), "wb").write(b"new-episode")
        open(os.path.join(new, "folder.jpg"), "wb").write(b"current-poster")

        f.rename_folder(old, "8.0", "IMDb")

        assert not os.path.isdir(old)
        assert os.path.isfile(os.path.join(new, "S01E02.mkv"))
        with open(os.path.join(new, "folder.jpg"), "rb") as fh:
            assert fh.read() == b"current-poster"

    def test_merge_user_data_conflict_still_leaves_source(self, staging):
        # Mixed: generated artifact (safe to discard) + user data (must
        # preserve). The user-data conflict triggers "Merge incomplete" but
        # the generated artifact is still cleaned up so the user only has
        # to deal with the real conflict.
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        open(os.path.join(old, "folder.jpg"), "wb").write(b"stale-poster")
        open(os.path.join(old, "S01E01.mkv"), "wb").write(b"source-version")
        open(os.path.join(new, "folder.jpg"), "wb").write(b"current-poster")
        open(os.path.join(new, "S01E01.mkv"), "wb").write(b"dest-version")

        f.rename_folder(old, "8.0", "IMDb")

        # User data left in source for manual resolution.
        assert os.path.isfile(os.path.join(old, "S01E01.mkv"))
        with open(os.path.join(old, "S01E01.mkv"), "rb") as fh:
            assert fh.read() == b"source-version"
        # Generated artifact was discarded from source (no longer there).
        assert not os.path.exists(os.path.join(old, "folder.jpg"))
        # Dest's user-data version untouched.
        with open(os.path.join(new, "S01E01.mkv"), "rb") as fh:
            assert fh.read() == b"dest-version"


# ---------- URL safety filter (Subtitle.vbs injection guard) ----------

class TestUrlSafety:
    def test_accepts_plain_https(self):
        assert f._is_safe_url("https://www.opensubtitles.com/en/movies/2024-foo")

    def test_rejects_double_quote(self):
        assert not f._is_safe_url('https://evil.example/" Set fso = ...')

    def test_rejects_newline(self):
        assert not f._is_safe_url("https://x.example/a\nb")

    def test_rejects_non_http(self):
        assert not f._is_safe_url("javascript:alert(1)")
        assert not f._is_safe_url("file:///c:/secret")

    def test_rejects_empty(self):
        assert not f._is_safe_url("")
        assert not f._is_safe_url(None)


# ---------- Log redaction ----------

class TestRedaction:
    def test_redacts_omdb_key(self, monkeypatch):
        monkeypatch.setattr(f, "OMDB_API_KEY", "SECRET_KEY_12345")
        msg = "GET https://www.omdbapi.com/?apikey=SECRET_KEY_12345&i=tt1 failed"
        assert "SECRET_KEY_12345" not in f._redact(msg)
        assert "<redacted>" in f._redact(msg)

    def test_pass_through_when_no_secret(self, monkeypatch):
        monkeypatch.setattr(f, "OMDB_API_KEY", "")
        assert f._redact("nothing to redact") == "nothing to redact"


# ---------- Sweep mode: cache TTL, env stuffing ----------

class TestSweep:
    def test_sweep_one_stuffs_env_and_processes(self, staging, make_series,
                                                 patch_providers, monkeypatch, clear_env_vars):
        folder = make_series("The Boys (2019)")
        patch_providers["imdb_rating"] = "8.6"
        fake_obj = {"id": 42, "imdbId": "tt1190634", "tvdbId": 355567,
                    "title": "The Boys", "year": 2019,
                    "originalLanguage": {"name": "English"}, "seriesType": "standard"}
        monkeypatch.setattr(f, "get_object_by_path", lambda svc, p: fake_obj)
        assert f._sweep_one("sonarr", folder) is True
        # Sweep doesn't create shortcuts/icons/tooltips — only renames.
        assert os.path.isdir(folder + " [IMDb 8.6]")
        # Cache should now have an entry for this IMDb ID.
        assert "tt1190634" in f._load_rating_cache()

    def test_sweep_one_returns_false_for_unknown(self, staging, make_series, monkeypatch):
        folder = make_series("Unknown Show (2024)")
        monkeypatch.setattr(f, "get_object_by_path", lambda svc, p: None)
        assert f._sweep_one("sonarr", folder) is False

    def test_rating_cache_freshness_skips(self, monkeypatch):
        # Force a cache entry that's brand new.
        monkeypatch.setattr(f, "_rating_cache", {"tt9999": {"checked_at": __import__("time").time(),
                                                             "rating": "9.0", "source": "IMDb"}})
        assert f._rating_cache_is_fresh("tt9999") is True

    def test_rating_cache_stale_does_not_skip(self, monkeypatch):
        import time as _t
        monkeypatch.setattr(f, "_rating_cache", {"tt9999": {"checked_at": _t.time() - 999 * 86400,
                                                             "rating": "9.0", "source": "IMDb"}})
        assert f._rating_cache_is_fresh("tt9999") is False


# ---------- --clear-cache / --refresh ----------

class TestCacheCommands:
    def test_clear_cache_deletes_file(self, monkeypatch, tmp_path):
        cache_file = tmp_path / ".rating_cache.json"
        cache_file.write_text('{"tt1":{"checked_at":1,"rating":"8.0","source":"IMDb"}}')
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_file))
        monkeypatch.setattr(f, "_rating_cache", None)
        assert f.clear_rating_cache() == 0
        assert not cache_file.exists()

    def test_refresh_removes_single_entry(self, monkeypatch, tmp_path):
        cache_file = tmp_path / ".rating_cache.json"
        cache_file.write_text(
            '{"tt1":{"checked_at":1,"rating":"8.0","source":"IMDb"},'
            ' "tt2":{"checked_at":2,"rating":"7.0","source":"IMDb"}}'
        )
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_file))
        monkeypatch.setattr(f, "_rating_cache", None)
        assert f.clear_rating_cache("tt1") == 0
        # The cache file should still exist with tt2 intact.
        assert cache_file.exists()
        import json as _json
        remaining = _json.loads(cache_file.read_text())
        assert "tt1" not in remaining
        assert "tt2" in remaining


# ---------- Tooltip toggle (ENABLE_SET_TOOLTIP) ----------

class TestTooltipToggle:
    def test_disabled_toggle_short_circuits(self, staging, make_series, monkeypatch):
        folder = make_series("Anything (2024)")
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", False)
        f.set_folder_tooltip(folder, "Some plot")
        # Nothing was written.
        assert not os.path.exists(os.path.join(folder, "desktop.ini"))


# ---------- OMDb response caching (S6) ----------

class TestOmdbCaching:
    def test_single_fetch_serves_both_callers(self, monkeypatch):
        calls = {"n": 0}
        def fake_get(url, timeout=15):
            calls["n"] += 1
            class _R:
                status_code = 200
                def json(self_): return {"imdbRating": "8.6", "Plot": "A pithy summary."}
            return _R()
        monkeypatch.setattr(f, "OMDB_API_KEY", "fake")
        monkeypatch.setattr(f, "_omdb_response_cache", {})
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())
        assert f.get_imdb_rating_from_omdb("tt1234567") == "8.6"
        assert f.get_omdb_plot("tt1234567") == "A pithy summary."
        assert calls["n"] == 1   # cached


# ---------- Version + CHANGELOG ----------

class TestVersion:
    def test_version_is_string(self):
        assert isinstance(f.__version__, str)
        # Sanity check it looks like semver (e.g., "1.0.0")
        parts = f.__version__.split(".")
        assert len(parts) >= 2
        assert all(p.isdigit() for p in parts[:2])


# ---------- ISO timestamps (back-compat: read float OR string) ----------

class TestRatingCacheTimestamps:
    def test_write_uses_iso_string(self, monkeypatch):
        cache = {}
        monkeypatch.setattr(f, "_rating_cache", cache)
        f._rating_cache_set("tt100", "8.0", "IMDb")
        # Stored as an ISO-8601 string (parseable by datetime.fromisoformat).
        ts = cache["tt100"]["checked_at"]
        assert isinstance(ts, str)
        from datetime import datetime as _dt
        _dt.fromisoformat(ts)   # raises if not parseable

    def test_legacy_float_timestamp_still_reads_as_fresh(self, monkeypatch):
        import time as _t
        monkeypatch.setattr(f, "_rating_cache", {"tt200": {
            "checked_at": _t.time(),   # legacy float epoch
            "rating": "8.0", "source": "IMDb"
        }})
        assert f._rating_cache_is_fresh("tt200") is True

    def test_iso_string_reads_as_fresh(self, monkeypatch):
        from datetime import datetime as _dt
        monkeypatch.setattr(f, "_rating_cache", {"tt300": {
            "checked_at": _dt.now().isoformat(timespec="seconds"),
            "rating": "8.0", "source": "IMDb"
        }})
        assert f._rating_cache_is_fresh("tt300") is True

    def test_iso_string_old_reads_as_stale(self, monkeypatch):
        # 100 days ago — past any reasonable TTL.
        from datetime import datetime as _dt, timedelta
        old = (_dt.now() - timedelta(days=100)).isoformat(timespec="seconds")
        monkeypatch.setattr(f, "_rating_cache", {"tt400": {
            "checked_at": old, "rating": "8.0", "source": "IMDb"
        }})
        assert f._rating_cache_is_fresh("tt400") is False

    def test_garbage_timestamp_treated_as_stale(self, monkeypatch):
        monkeypatch.setattr(f, "_rating_cache", {"tt500": {
            "checked_at": "not-a-date", "rating": "8.0", "source": "IMDb"
        }})
        assert f._rating_cache_is_fresh("tt500") is False


# ---------- Auto-discovery of sweep roots ----------

class TestRootDiscovery:
    def test_discover_returns_paths_from_both_services(self, monkeypatch):
        def fake_http():
            class _S:
                @staticmethod
                def get(url, headers=None, timeout=5):
                    class _R:
                        status_code = 200
                        def json(self_):
                            if "/movie" in url or "7878" in url or "radarr" in url.lower():
                                return [{"path": r"E:\Movies"}]
                            return [{"path": r"D:\TV Shows"}, {"path": r"D:\Anime"}]
                    return _R()
            return _S()
        monkeypatch.setattr(f, "SONARR_API_KEY", "fakesonarr")
        monkeypatch.setattr(f, "RADARR_API_KEY", "fakeradarr")
        monkeypatch.setattr(f, "SONARR_API_URL", "http://localhost:8989")
        monkeypatch.setattr(f, "RADARR_API_URL", "http://localhost:7878")
        monkeypatch.setattr(f, "http", fake_http)
        roots = f._discover_sweep_roots()
        # Should have entries from both Sonarr and Radarr.
        services = {svc for _, svc in roots}
        assert "sonarr" in services
        assert "radarr" in services

    def test_discover_skips_unconfigured_service(self, monkeypatch):
        monkeypatch.setattr(f, "SONARR_API_KEY", "")     # not configured
        monkeypatch.setattr(f, "RADARR_API_KEY", "")     # not configured
        roots = f._discover_sweep_roots()
        assert roots == []

    def test_discover_swallows_errors(self, monkeypatch):
        def fake_http():
            class _S:
                @staticmethod
                def get(url, headers=None, timeout=5):
                    raise ConnectionError("nope")
            return _S()
        monkeypatch.setattr(f, "SONARR_API_KEY", "x")
        monkeypatch.setattr(f, "RADARR_API_KEY", "x")
        monkeypatch.setattr(f, "http", fake_http)
        assert f._discover_sweep_roots() == []   # no crash


# ---------- Setup-help sidecar ----------

class TestSetupHelp:
    def test_missing_omdb_writes_file(self, monkeypatch, tmp_path):
        setup_path = tmp_path / "arr_finisher_setup.txt"
        monkeypatch.setattr(f, "_SETUP_HELP_PATH", str(setup_path))
        monkeypatch.setattr(f, "OMDB_API_KEY", "")
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", False)
        missing = f._check_critical_config()
        assert any(name == "OMDB_API_KEY" for name, _ in missing)
        f._update_setup_help(missing)
        assert setup_path.exists()
        content = setup_path.read_text(encoding="utf-8")
        assert "OMDB_API_KEY" in content

    def test_healthy_config_clears_stale_file(self, monkeypatch, tmp_path):
        setup_path = tmp_path / "arr_finisher_setup.txt"
        setup_path.write_text("stale notice")
        monkeypatch.setattr(f, "_SETUP_HELP_PATH", str(setup_path))
        # No missing config — calling update with [] should delete the file.
        f._update_setup_help([])
        assert not setup_path.exists()

    def test_sonarr_event_requires_sonarr_key(self, monkeypatch):
        monkeypatch.setattr(f, "OMDB_API_KEY", "set")
        monkeypatch.setattr(f, "SONARR_API_KEY", "")
        monkeypatch.setattr(f, "RADARR_API_KEY", "set")
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", False)
        # Sonarr webhook -> SONARR_API_KEY required, RADARR_API_KEY not.
        missing = f._check_critical_config(sonarr_event="download")
        names = [n for n, _ in missing]
        assert "SONARR_API_KEY" in names
        assert "RADARR_API_KEY" not in names


# ---------- IMDb ratings file (primary rating source) ----------

def _ratings_gz(rows):
    """A gzipped title.ratings.tsv with the given (tconst, rating, votes) rows."""
    body = "tconst\taverageRating\tnumVotes\n" + "".join(
        f"{t}\t{r}\t{v}\n" for t, r, v in rows)
    return gzip.compress(body.encode("utf-8"))


class _FakeDownload:
    """Stand-in for f.http() serving GETs of the ratings file."""
    def __init__(self, status=200, content=b""):
        self.calls = []
        self._status = status
        self._content = content
    def __call__(self):
        return self
    def get(self, url, headers=None, timeout=None, stream=False):
        self.calls.append({"url": url, "headers": headers or {}})
        outer = self
        class _Resp:
            status_code = outer._status
            def iter_content(self_, size):
                yield outer._content
        return _Resp()


class TestImdbRatingsFile:
    ROWS = [("tt0000001", "5.7", "2100"), ("tt10", "7.0", "5"),
            ("tt28535715", "6.5", "12157")]

    @pytest.fixture
    def path(self, monkeypatch):
        monkeypatch.setattr(f, "_imdb_ratings_blob", None)   # undo the autouse stub
        return f.IMDB_RATINGS_PATH

    def _write(self, path, rows, age_hours=0):
        with open(path, "wb") as fh:
            fh.write(_ratings_gz(rows))
        when = time.time() - age_hours * 3600
        os.utime(path, (when, when))

    def test_fresh_file_used_without_download(self, path, monkeypatch):
        self._write(path, self.ROWS, age_hours=1)
        client = _FakeDownload(status=500)
        monkeypatch.setattr(f, "http", client)
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        assert f.get_imdb_rating_from_dataset("tt0000001") == "5.7"   # first row
        assert client.calls == []

    def test_id_match_is_exact(self, path):
        self._write(path, self.ROWS)
        assert f.get_imdb_rating_from_dataset("tt10") == "7.0"
        assert f.get_imdb_rating_from_dataset("tt1") == "N/A"

    def test_missing_file_is_downloaded(self, path, monkeypatch):
        client = _FakeDownload(status=200, content=_ratings_gz(self.ROWS))
        monkeypatch.setattr(f, "http", client)
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        assert os.path.exists(path)
        assert client.calls[0]["url"] == f.IMDB_RATINGS_URL
        assert "If-Modified-Since" not in client.calls[0]["headers"]

    def test_stale_file_unchanged_on_server_is_kept(self, path, monkeypatch):
        self._write(path, self.ROWS, age_hours=30)
        client = _FakeDownload(status=304)
        monkeypatch.setattr(f, "http", client)
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        assert "If-Modified-Since" in client.calls[0]["headers"]
        # TTL clock restarted, so the next process doesn't ask again.
        assert time.time() - os.path.getmtime(path) < 60

    def test_stale_file_replaced_by_newer_one(self, path, monkeypatch):
        self._write(path, [("tt28535715", "6.4", "11000")], age_hours=30)
        monkeypatch.setattr(f, "http", _FakeDownload(
            status=200, content=_ratings_gz([("tt28535715", "6.5", "12157")])))
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        f._imdb_ratings_blob = None
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"   # on disk too

    def test_failed_download_uses_stale_file(self, path, monkeypatch):
        self._write(path, self.ROWS, age_hours=30)
        monkeypatch.setattr(f, "http", _FakeDownload(status=503))
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"

    def test_corrupt_download_keeps_old_file(self, path, monkeypatch):
        self._write(path, self.ROWS, age_hours=30)
        monkeypatch.setattr(f, "http", _FakeDownload(status=200, content=b"<html>"))
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        leftovers = [n for n in os.listdir(os.path.dirname(path)) if n.endswith(".tmp")]
        assert leftovers == []

    def test_no_file_and_no_download_returns_na(self, path, monkeypatch):
        monkeypatch.setattr(f, "http", _FakeDownload(status=503))
        assert f.get_imdb_rating_from_dataset("tt28535715") == "N/A"

    def test_file_read_once_per_process(self, path):
        self._write(path, self.ROWS)
        assert f.get_imdb_rating_from_dataset("tt28535715") == "6.5"
        os.remove(path)
        assert f.get_imdb_rating_from_dataset("tt0000001") == "5.7"

    def test_empty_imdb_id_returns_na(self, path):
        assert f.get_imdb_rating_from_dataset("") == "N/A"
        assert f.get_imdb_rating_from_dataset(None) == "N/A"


# ---------- IMDb GraphQL (original title) ----------

class _FakeHttp:
    """Minimal stand-in for f.http() — captures the last POST and returns
    a canned response."""
    def __init__(self, status=200, body=None):
        self.last = None
        self._status = status
        self._body = body or {}
    def __call__(self):
        return self
    def post(self, url, headers=None, json=None, timeout=None):
        self.last = {"url": url, "headers": headers, "json": json}
        class _R:
            status_code = self._status
            _body = self._body
            def json(self_): return self_._body
        # Bind outer state into _R via closure
        outer = self
        class _Resp:
            status_code = outer._status
            def json(self_): return outer._body
        return _Resp()


class TestGraphQLOriginalTitle:
    def test_sends_client_name_header(self, monkeypatch):
        body = {"data": {"title": {
            "titleText": {"text": "Daemons of the Shadow Realm"},
            "originalTitleText": {"text": "Yomi no Tsugai"},
        }}}
        client = _FakeHttp(status=200, body=body)
        monkeypatch.setattr(f, "http", client)

        assert f.get_imdb_original_title("tt28506314") == "Yomi no Tsugai"
        assert client.last["headers"]["x-imdb-client-name"] == "imdb-web-next-localized"

    def test_refusal_logs_status_code(self, monkeypatch):
        errors = []
        monkeypatch.setattr(f, "http", _FakeHttp(status=403, body={}))
        monkeypatch.setattr(f, "log_err", errors.append)
        assert f.get_imdb_original_title("tt28506314") == ""
        assert errors == ["IMDb original-title request refused: HTTP 403"]


class TestGraphQLRating:
    def test_sends_client_name_header(self, monkeypatch):
        body = {"data": {"title": {"ratingsSummary": {"aggregateRating": 9.3}}}}
        client = _FakeHttp(status=200, body=body)
        monkeypatch.setattr(f, "http", client)

        assert f.get_imdb_rating_from_graphql("tt0111161") == "9.3"
        assert client.last["headers"]["x-imdb-client-name"] == "imdb-web-next-localized"

    def test_null_rating_returns_na(self, monkeypatch):
        body = {"data": {"title": {"ratingsSummary": {"aggregateRating": None}}}}
        monkeypatch.setattr(f, "http", _FakeHttp(status=200, body=body))
        assert f.get_imdb_rating_from_graphql("tt999") == "N/A"

    def test_403_returns_na(self, monkeypatch):
        errors = []
        monkeypatch.setattr(f, "http", _FakeHttp(status=403, body={}))
        monkeypatch.setattr(f, "log_err", errors.append)
        assert f.get_imdb_rating_from_graphql("tt0111161") == "N/A"
        assert any("403" in e for e in errors)


class TestGetImdbRating:
    """get_imdb_rating: GraphQL first, then ratings file, then OMDb."""

    def test_prefers_graphql(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_rating_from_graphql", lambda _id: "9.3")
        monkeypatch.setattr(f, "get_imdb_rating_from_dataset", lambda _id: "9.2")
        monkeypatch.setattr(f, "get_imdb_rating_from_omdb", lambda _id: "9.0")
        assert f.get_imdb_rating("tt1") == "9.3"

    def test_falls_back_to_dataset_when_graphql_misses(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_rating_from_graphql", lambda _id: "N/A")
        monkeypatch.setattr(f, "get_imdb_rating_from_dataset", lambda _id: "8.5")
        monkeypatch.setattr(f, "get_imdb_rating_from_omdb", lambda _id: "7.0")
        assert f.get_imdb_rating("tt1") == "8.5"

    def test_falls_back_to_omdb_when_both_miss(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_rating_from_graphql", lambda _id: "N/A")
        monkeypatch.setattr(f, "get_imdb_rating_from_dataset", lambda _id: "N/A")
        monkeypatch.setattr(f, "get_imdb_rating_from_omdb", lambda _id: "7.0")
        assert f.get_imdb_rating("tt1") == "7.0"

    def test_all_miss_returns_na(self, monkeypatch):
        monkeypatch.setattr(f, "get_imdb_rating_from_graphql", lambda _id: "N/A")
        monkeypatch.setattr(f, "get_imdb_rating_from_dataset", lambda _id: "N/A")
        monkeypatch.setattr(f, "get_imdb_rating_from_omdb", lambda _id: "N/A")
        assert f.get_imdb_rating("tt1") == "N/A"

    def test_empty_imdb_id_returns_na(self):
        assert f.get_imdb_rating("") == "N/A"


# ---------- _load_env_file (matched-quote stripping) ----------

class TestEnvLoader:
    def _load(self, tmp_path, monkeypatch, lines):
        # Scrub the keys we're about to set so the "real env wins" guard
        # doesn't no-op our test data.
        for line in lines:
            if "=" in line and not line.strip().startswith("#"):
                k = line.split("=", 1)[0].strip()
                monkeypatch.delenv(k, raising=False)
        path = tmp_path / ".env"
        path.write_text("\n".join(lines), encoding="utf-8")
        f._load_env_file(str(path))

    def test_strips_matching_double_quotes(self, tmp_path, monkeypatch):
        self._load(tmp_path, monkeypatch, ['ARRTEST_DQ="hello"'])
        assert os.environ["ARRTEST_DQ"] == "hello"

    def test_strips_matching_single_quotes(self, tmp_path, monkeypatch):
        self._load(tmp_path, monkeypatch, ["ARRTEST_SQ='hello'"])
        assert os.environ["ARRTEST_SQ"] == "hello"

    def test_preserves_mismatched_quotes(self, tmp_path, monkeypatch):
        # KEY="a'b" used to become a'b under the naive strip; should stay a'b
        # (i.e. only the outer quotes are stripped, the inner ' is preserved).
        self._load(tmp_path, monkeypatch, ["""ARRTEST_MIX="a'b" """])
        assert os.environ["ARRTEST_MIX"] == "a'b"

    def test_no_quotes_passes_through(self, tmp_path, monkeypatch):
        self._load(tmp_path, monkeypatch, ["ARRTEST_NQ=plain"])
        assert os.environ["ARRTEST_NQ"] == "plain"

    def test_real_env_wins(self, tmp_path, monkeypatch):
        monkeypatch.setenv("ARRTEST_PRECEDENCE", "from-real-env")
        path = tmp_path / ".env"
        path.write_text("ARRTEST_PRECEDENCE=from-file\n", encoding="utf-8")
        f._load_env_file(str(path))
        assert os.environ["ARRTEST_PRECEDENCE"] == "from-real-env"

    def test_comment_and_blank_ignored(self, tmp_path, monkeypatch):
        monkeypatch.delenv("ARRTEST_AFTER_BLANK", raising=False)
        self._load(tmp_path, monkeypatch, [
            "# comment",
            "",
            "ARRTEST_AFTER_BLANK=ok",
        ])
        assert os.environ["ARRTEST_AFTER_BLANK"] == "ok"


# ---------- set_folder_tooltip desktop.ini parser/rewriter ----------

class TestTooltipWriter:
    def test_creates_new_desktop_ini(self, tmp_path, monkeypatch):
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        folder = tmp_path / "show"
        folder.mkdir()
        f.set_folder_tooltip(str(folder), "Plot summary  [IMDb 8.0]")
        ini = folder / "desktop.ini"
        assert ini.exists()
        content = ini.read_bytes().decode("utf-16")
        assert "[.ShellClassInfo]" in content
        assert "InfoTip=Plot summary  [IMDb 8.0]" in content

    def test_replaces_existing_infotip(self, tmp_path, monkeypatch):
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        folder = tmp_path / "show"
        folder.mkdir()
        ini = folder / "desktop.ini"
        ini.write_bytes(
            ("[.ShellClassInfo]\r\nInfoTip=OLD\r\nIconResource=poster.ico,0\r\n"
             ).encode("utf-16")
        )
        f.set_folder_tooltip(str(folder), "NEW tooltip")
        text = ini.read_bytes().decode("utf-16")
        assert "InfoTip=NEW tooltip" in text
        assert "InfoTip=OLD" not in text
        # Existing IconResource line must be preserved.
        assert "IconResource=poster.ico,0" in text

    def test_idempotent_when_tooltip_unchanged(self, tmp_path, monkeypatch):
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        folder = tmp_path / "show"
        folder.mkdir()
        f.set_folder_tooltip(str(folder), "Same tooltip")
        ini = folder / "desktop.ini"
        first_mtime = ini.stat().st_mtime_ns
        # Force a different timestamp by waiting 1 ms, then re-set with the
        # same value. The file should not be rewritten.
        import time as _t
        _t.sleep(0.01)
        f.set_folder_tooltip(str(folder), "Same tooltip")
        assert ini.stat().st_mtime_ns == first_mtime

    def test_disabled_toggle_short_circuits(self, tmp_path, monkeypatch):
        # Carried-over coverage from TestTooltipToggle, but consolidated here.
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", False)
        folder = tmp_path / "show"
        folder.mkdir()
        f.set_folder_tooltip(str(folder), "ignored")
        assert not (folder / "desktop.ini").exists()


# ---------- create_folder_icon: only skip when icon already declared ----------

def _fake_build_writing_ico(record):
    """Return a _build_folder_ico stand-in that records calls and writes a
    placeholder folder.ico so the rest of create_folder_icon can proceed."""
    def _build(poster, ico):
        record["n"] = record.get("n", 0) + 1
        with open(ico, "wb") as fh:
            fh.write(b"ico")
        return True
    return _build


class TestFolderIconSkip:
    def test_tooltip_only_desktop_ini_does_not_block_icon(self, tmp_path, monkeypatch):
        # Simulate the scenario: an earlier run wrote a tooltip (so
        # desktop.ini exists) but never wrote an IconResource line. A later
        # run with ENABLE_CREATE_FOLDER_ICON=True must NOT short-circuit.
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        (folder / "desktop.ini").write_bytes(
            "[.ShellClassInfo]\r\nInfoTip=tooltip without icon\r\n".encode("utf-16")
        )
        built = {}
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico(built))
        f.create_folder_icon(str(folder))
        assert built.get("n") == 1   # the icon was built (not short-circuited)

    def test_desktop_ini_with_icon_resource_skips(self, tmp_path, monkeypatch):
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        (folder / "desktop.ini").write_bytes(
            "[.ShellClassInfo]\r\nIconResource=poster.ico,0\r\n".encode("utf-16")
        )
        built = {}
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico(built))
        f.create_folder_icon(str(folder))
        assert built.get("n") is None   # short-circuited; never built

    def test_no_poster_skips(self, tmp_path, monkeypatch):
        # No folder.jpg → nothing to build an icon from; must skip cleanly.
        folder = tmp_path / "show"
        folder.mkdir()
        built = {}
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico(built))
        f.create_folder_icon(str(folder))
        assert built.get("n") is None


# ---------- _build_folder_ico: native poster -> multi-size .ico ----------

class TestBuildFolderIco:
    def test_produces_all_sizes_on_transparent_canvas(self, tmp_path):
        from PIL import Image
        jpg = tmp_path / "folder.jpg"
        # 2:3 poster, to exercise the fit-and-center-pad path.
        Image.new("RGB", (600, 900), (200, 30, 30)).save(str(jpg), "JPEG")
        ico = tmp_path / "folder.ico"
        assert f._build_folder_ico(str(jpg), str(ico)) is True
        with Image.open(str(ico)) as im:
            assert set(im.ico.sizes()) == {(s, s) for s in f._ICO_SIZES}
            # 256 frame is a square canvas with transparent padding around a
            # portrait poster — the top-left corner must be fully transparent.
            frame = im.ico.getimage((256, 256)).convert("RGBA")
            assert frame.getpixel((0, 0))[3] == 0

    def test_returns_false_on_unreadable_image(self, tmp_path):
        bad = tmp_path / "folder.jpg"
        bad.write_bytes(b"this is not an image")
        ico = tmp_path / "folder.ico"
        assert f._build_folder_ico(str(bad), str(ico)) is False
        assert not ico.exists()           # no partial/leftover .ico


# ---------- _apply_icon_to_desktop_ini: icon keys, preserve InfoTip ----------

class TestApplyIconToDesktopIni:
    def test_writes_icon_keys_and_foldertype(self, tmp_path):
        folder = tmp_path / "show"
        folder.mkdir()
        assert f._apply_icon_to_desktop_ini(str(folder)) is True
        text = (folder / "desktop.ini").read_bytes().decode("utf-16")
        assert "IconResource=folder.ico,0" in text
        assert "IconFile=folder.ico" in text
        assert "IconIndex=0" in text
        assert "FolderType=Videos" in text

    def test_preserves_existing_infotip(self, tmp_path):
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "desktop.ini").write_bytes(
            "[.ShellClassInfo]\r\nInfoTip=Keep this plot\r\n".encode("utf-16")
        )
        assert f._apply_icon_to_desktop_ini(str(folder)) is True
        text = (folder / "desktop.ini").read_bytes().decode("utf-16")
        assert "InfoTip=Keep this plot" in text
        assert "IconResource=folder.ico,0" in text


# ---------- --force / FORCE_REBUILD: bypass idempotency skips ----------

class TestForceRebuild:
    def test_icon_skip_bypassed_when_forced(self, tmp_path, monkeypatch):
        # An IconResource line normally short-circuits create_folder_icon.
        # With FORCE_REBUILD=True, the icon must be rebuilt anyway.
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        (folder / "desktop.ini").write_bytes(
            "[.ShellClassInfo]\r\nIconResource=poster.ico,0\r\n".encode("utf-16")
        )
        built = {}
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico(built))
        f.create_folder_icon(str(folder))
        assert built.get("n") == 1   # rebuilt despite an existing IconResource

    def test_icon_wipes_existing_files_when_forced(self, tmp_path, monkeypatch):
        # --force must delete folder.ico + desktop.ini BEFORE the rebuild, so
        # Windows drops its cached icon for this folder path.
        folder = tmp_path / "show"
        folder.mkdir()
        ico = folder / "folder.ico"
        ini = folder / "desktop.ini"
        jpg = folder / "folder.jpg"
        ico.write_bytes(b"old-icon-bytes")
        ini.write_bytes("[.ShellClassInfo]\r\nIconResource=folder.ico,0\r\n".encode("utf-16"))
        jpg.write_bytes(b"poster-source")   # must be preserved (icon source)

        present_at_build = {}
        def fake_build(poster, ico_path):
            # Snapshot which files exist when the rebuild starts.
            present_at_build["ico"] = ico.exists()
            present_at_build["ini"] = ini.exists()
            present_at_build["jpg"] = jpg.exists()
            with open(ico_path, "wb") as fh:
                fh.write(b"ico")
            return True
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "_build_folder_ico", fake_build)
        f.create_folder_icon(str(folder))
        assert present_at_build["ico"] is False, "folder.ico must be wiped before rebuild"
        assert present_at_build["ini"] is False, "desktop.ini must be wiped before rebuild"
        assert present_at_build["jpg"] is True,  "folder.jpg must be preserved (icon source)"

    def test_icon_does_not_wipe_without_force(self, tmp_path, monkeypatch):
        # Without --force, the wipe must NOT happen — webhook + sweep behavior
        # relies on the idempotency skip, not on pre-deleting files.
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        # No existing desktop.ini → create_folder_icon proceeds past the skip,
        # but should not pre-delete anything else.
        ico = folder / "folder.ico"
        ico.write_bytes(b"do-not-delete-me")
        present = {}
        def fake_build(poster, ico_path):
            present["ico"] = ico.exists()
            return True   # don't overwrite — we're checking the wipe didn't run
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "FORCE_REBUILD", False)
        monkeypatch.setattr(f, "_build_folder_ico", fake_build)
        f.create_folder_icon(str(folder))
        assert present["ico"] is True, "folder.ico must NOT be wiped when --force is off"

    def test_tooltip_rewritten_when_forced(self, tmp_path, monkeypatch):
        # Tooltip normally skipped when InfoTip matches. --force rewrites it.
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        folder = tmp_path / "show"
        folder.mkdir()
        f.set_folder_tooltip(str(folder), "Same tooltip")
        ini = folder / "desktop.ini"
        first_mtime = ini.stat().st_mtime_ns
        import time as _t
        _t.sleep(0.01)
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        f.set_folder_tooltip(str(folder), "Same tooltip")
        # Force-rebuild should rewrite even though content is identical.
        assert ini.stat().st_mtime_ns != first_mtime

    def test_existing_lnk_recreated_when_forced(self, tmp_path, monkeypatch):
        # _write_lnk normally short-circuits on existing files. --force deletes
        # and recreates them.
        lnk = tmp_path / "Existing.lnk"
        lnk.write_text("placeholder")   # pretend an old shortcut is here
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        # Stub the COM bits — we only care that the old file gets deleted and
        # _write_lnk proceeds past the existence check.
        monkeypatch.setattr(f, "HAS_WIN32COM", False)   # logs an error after deletion, then returns
        f._write_lnk(str(lnk), "https://example.com", "Existing")
        # File was removed (and not recreated because HAS_WIN32COM=False).
        assert not lnk.exists()

    def test_existing_lnk_kept_when_not_forced(self, tmp_path, monkeypatch):
        # Sanity counterpart: without --force, _write_lnk leaves existing files alone.
        lnk = tmp_path / "Existing.lnk"
        lnk.write_text("placeholder")
        monkeypatch.setattr(f, "FORCE_REBUILD", False)
        monkeypatch.setattr(f, "FORCE_REGENERATE_SHORTCUTS", False)
        f._write_lnk(str(lnk), "https://example.com", "Existing")
        # File untouched.
        assert lnk.read_text() == "placeholder"


# ---------- --force CLI guards ----------

class TestForceCliGuards:
    def _run_main(self, argv, monkeypatch):
        """Invoke f.main() with argv; return SystemExit code (argparse uses exit)."""
        monkeypatch.setattr("sys.argv", ["arr_finisher.py"] + argv)
        try:
            f.main()
        except SystemExit as e:
            return e.code
        return 0

    def test_force_without_service_path_errors(self, monkeypatch, capsys):
        rc = self._run_main(["--force"], monkeypatch)
        # argparse.error exits with code 2 and prints to stderr.
        assert rc == 2
        err = capsys.readouterr().err
        assert "--force" in err and "--service" in err

    def test_force_with_sweep_errors(self, monkeypatch, capsys):
        rc = self._run_main(["--sweep", "--force", "--service", "radarr",
                             "--path", "x"], monkeypatch)
        assert rc == 2
        err = capsys.readouterr().err
        assert "--force" in err and "--sweep" in err


# ---------- _save_rating_cache dirty flag ----------

class TestRatingCacheDirtyFlag:
    def test_no_write_when_clean(self, monkeypatch, tmp_path):
        cache_path = tmp_path / ".rating_cache.json"
        cache_path.write_text('{"tt1":{"checked_at":1,"rating":"8.0","source":"IMDb"}}')
        before_mtime = cache_path.stat().st_mtime_ns
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_path))
        monkeypatch.setattr(f, "_rating_cache", None)
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        # Force a lazy load (mark cache as loaded but not dirty)
        f._load_rating_cache()
        f._save_rating_cache()
        # File should be untouched — no write happened.
        assert cache_path.stat().st_mtime_ns == before_mtime

    def test_writes_after_set(self, monkeypatch, tmp_path):
        cache_path = tmp_path / ".rating_cache.json"
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_path))
        monkeypatch.setattr(f, "_rating_cache", {})
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        f._rating_cache_set("tt99", "8.4", "IMDb")
        f._save_rating_cache()
        assert cache_path.exists()
        import json as _json
        loaded = _json.loads(cache_path.read_text())
        assert "tt99" in loaded


# ---------- HIGH-1 / HIGH-2: DRY_RUN respected by force-flag wipe paths ----------

class TestForceDryRun:
    """Regression: --force --dry-run (or --regenerate-shortcuts --dry-run)
    must not mutate disk. Previously, the os.remove in _write_lnk and the
    bulk wipe in create_shortcuts ran before the DRY_RUN check, deleting
    files in what was supposed to be a preview-only run."""

    def test_write_lnk_does_not_delete_under_dry_run(self, tmp_path, monkeypatch):
        lnk = tmp_path / "Existing.lnk"
        lnk.write_text("ORIGINAL")
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "DRY_RUN", True)
        f._write_lnk(str(lnk), "https://example.com", "Existing")
        assert lnk.exists()
        assert lnk.read_text() == "ORIGINAL"

    def test_write_lnk_does_not_delete_under_dry_run_regen_shortcuts(self, tmp_path, monkeypatch):
        # Same guarantee for the FORCE_REGENERATE_SHORTCUTS path (used by
        # --regenerate-shortcuts) — both flags share the wipe codepath.
        lnk = tmp_path / "Existing.lnk"
        lnk.write_text("ORIGINAL")
        monkeypatch.setattr(f, "FORCE_REGENERATE_SHORTCUTS", True)
        monkeypatch.setattr(f, "DRY_RUN", True)
        f._write_lnk(str(lnk), "https://example.com", "Existing")
        assert lnk.read_text() == "ORIGINAL"

    def test_create_shortcuts_bulk_wipe_skipped_under_dry_run(self, tmp_path, monkeypatch):
        folder = tmp_path / "show"
        folder.mkdir()
        links = folder / "Links"
        links.mkdir()
        lnk = links / "IMDb.lnk"
        vbs = links / "Subtitle.vbs"
        lnk.write_text("PRESERVE")
        vbs.write_text("PRESERVE")
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "DRY_RUN", True)
        f.create_shortcuts("radarr", str(folder), "tt1", "123", "Show",
                           is_korean=False, is_anime=False, year="2024")
        assert lnk.exists() and lnk.read_text() == "PRESERVE"
        assert vbs.exists() and vbs.read_text() == "PRESERVE"

    def test_makedirs_skipped_under_dry_run(self, tmp_path, monkeypatch):
        folder = tmp_path / "show"
        folder.mkdir()
        # Links/ doesn't exist yet
        monkeypatch.setattr(f, "DRY_RUN", True)
        f.create_shortcuts("radarr", str(folder), "tt1", "123", "Show",
                           is_korean=False, is_anime=False, year="2024")
        # Under DRY_RUN, no Links/ directory should appear on disk.
        assert not (folder / "Links").exists()


# ---------- HIGH-3: get_mdl_rating malformed-JSON treated as transient ----------

class TestKuryanaMalformedJson:
    """Regression: malformed JSON from a kuryana mirror used to mask outages.
    Mirror 0 returns 200 + garbage, mirror 1 unreachable — function used to
    return None (silently falling back to IMDb), masking the real outage."""

    def _stub_http(self, monkeypatch, responses):
        """`responses` is a list of either ('json', body_dict) | ('raise', exc) | ('status', code)."""
        idx = {"n": 0}
        def fake_get(url, timeout=15):
            i = idx["n"]
            idx["n"] += 1
            if i >= len(responses):
                raise ConnectionError("ran out of stubbed responses")
            kind, payload = responses[i]
            if kind == "raise":
                raise payload
            if kind == "status":
                class _R:
                    status_code = payload
                    def json(self_):
                        return {}
                return _R()
            class _R:
                status_code = 200
                def json(self_):
                    if isinstance(payload, Exception):
                        raise payload
                    return payload
            return _R()
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())

    def test_all_mirrors_5xx_raises(self, monkeypatch):
        self._stub_http(monkeypatch, [("status", 503), ("status", 503)])
        with pytest.raises(f.ProviderUnavailable):
            f.get_mdl_rating("Test", year="2024")

    def test_malformed_then_network_error_raises(self, monkeypatch):
        # The exact bug: mirror 0 returns 200 with body that can't be parsed
        # as JSON; mirror 1 is unreachable. Both mirrors effectively failed;
        # contract says raise, not return None.
        self._stub_http(monkeypatch, [
            ("json", ValueError("malformed")),
            ("raise", ConnectionError("mirror 1 down")),
        ])
        with pytest.raises(f.ProviderUnavailable):
            f.get_mdl_rating("Test", year="2024")

    def test_malformed_then_good_returns_match(self, monkeypatch):
        # If mirror 0 is broken but mirror 1 gives a clean response with a
        # confident match, we should return that match.
        self._stub_http(monkeypatch, [
            ("json", ValueError("malformed")),
            ("json", {"results": {"dramas": [
                {"title": "Test Show", "year": "2024", "type": "Korean Drama",
                 "rating": "8.5", "slug": "12345-test-show"}
            ]}}),
        ])
        result = f.get_mdl_rating("Test Show", year="2024")
        assert result == ("8.5", "MDL")

    def test_404_then_404_returns_none(self, monkeypatch):
        # Both mirrors responsive but no resource — return None (no match),
        # NOT raise. Confirms 404 doesn't get mistaken for "transient".
        self._stub_http(monkeypatch, [("status", 404), ("status", 404)])
        assert f.get_mdl_rating("Nonexistent", year="2024") is None

    def test_403_then_429_raises(self, monkeypatch):
        # Regression: kuryana relays MDL's Cloudflare block as a 403, and the
        # Vercel mirror answers its bot checkpoint with a 429. That 403 used to
        # count as "responsive, no match" -> silent IMDb fallback that renamed
        # every Korean folder from [MDL x] to [IMDb x] during the outage.
        self._stub_http(monkeypatch, [("status", 403), ("status", 429)])
        with pytest.raises(f.ProviderUnavailable):
            f.get_mdl_rating("Dear X", year="2025")


# ---------- MyDramaList scraped directly (primary MDL source) ----------

def _mdl_card(mdl_id, slug, title, meta, score, box_class="box"):
    """One search-result card, trimmed from a real mydramalist.com/search page."""
    return f'''<div id="mdl-{mdl_id}" class="{box_class}">
<div class="box-body"><div class="row">
<div class="col-xs-3 row-cell film-cover cover"><div class="item">
<a class="block" href="/{slug}"><img class="img-responsive cover lazy" alt="{title}"/></a>
</div></div>
<div class="col-xs-9 row-cell content">
<div class="ranking pull-right"><span>#2177</span></div>
<h6 class="text-primary title"><a href="/{slug}">{title}</a>
<a class="btn simple btn-manage-list" rel="nofollow" data-id="{mdl_id}"><span><i class="far fa-plus"></i></span></a>
</h6>
<span class="text-muted">{meta}</span>
<p><span class="rating"><span class="fill" style="width:81%"></span></span> <span class="p-l-xs score">{score}</span></p>
<p>Synopsis&#8230;</p>
</div></div></div></div>
'''

_MDL_SEARCH_PAGE = (
    '<html><body><span class="text-muted">6 hours ago</span>'
    + _mdl_card(688265, "688265-dear-x", "Dear X", "Korean Drama - 2025, 12 episodes", "8.1")
    + _mdl_card(15510, "15510-lady-ninja-kaede", "Lady Ninja Kaede", "Japanese Movie - 2007", "5.5",
                box_class="box noa-enabled")
    + _mdl_card(772393, "772393-maid-of-vengeance", "The King&#39;s Maid",
                "Taiwanese Drama - TBA, 8 episodes", "")
    + '<div class="box light">sidebar</div></body></html>'
)

_MDL_NO_RESULTS_PAGE = '<html><body><p>There are no results matching the query.</p></body></html>'


class _FakeMdlResponse:
    def __init__(self, status_code, text=""):
        self.status_code = status_code
        self.text = text


class TestParseMdlSearch:
    def test_parses_cards_into_kuryana_shape(self):
        assert f._parse_mdl_search(_MDL_SEARCH_PAGE) == [
            {"slug": "688265-dear-x", "title": "Dear X", "type": "Korean Drama",
             "year": "2025", "rating": "8.1"},
            # Extra classes on the card ("box noa-enabled") must not hide it.
            {"slug": "15510-lady-ninja-kaede", "title": "Lady Ninja Kaede",
             "type": "Japanese Movie", "year": "2007", "rating": "5.5"},
            # Unscored, undated (TBA) title; HTML entities unescaped.
            {"slug": "772393-maid-of-vengeance", "title": "The King's Maid",
             "type": "Taiwanese Drama", "year": "TBA", "rating": ""},
        ]

    def test_no_cards_returns_empty(self):
        assert f._parse_mdl_search(_MDL_NO_RESULTS_PAGE) == []


class TestMdlSearchDirect:
    def _stub(self, monkeypatch, resp):
        seen = []
        def fake_get(url):
            seen.append(url)
            if isinstance(resp, Exception):
                raise resp
            return resp
        monkeypatch.setattr(f, "_mdl_get", fake_get)
        return seen

    def test_results_page_parsed(self, monkeypatch):
        seen = self._stub(monkeypatch, _FakeMdlResponse(200, _MDL_SEARCH_PAGE))
        dramas = f._mdl_search_direct("Dear X")
        assert dramas[0]["slug"] == "688265-dear-x"
        assert seen == ["https://mydramalist.com/search?q=Dear%20X"]

    def test_genuine_no_results_is_empty_list(self, monkeypatch):
        self._stub(monkeypatch, _FakeMdlResponse(200, _MDL_NO_RESULTS_PAGE))
        assert f._mdl_search_direct("XXYYZZ") == []

    def test_cloudflare_challenge_is_unavailable(self, monkeypatch):
        self._stub(monkeypatch, _FakeMdlResponse(403, "<title>Just a moment...</title>"))
        assert f._mdl_search_direct("Dear X") is None

    def test_unrecognised_200_page_is_unavailable(self, monkeypatch):
        # A markup change (or a 200 interstitial) parses to zero cards. That
        # must read as an outage, NOT "no match" — otherwise one MDL redesign
        # would rebrand the whole Korean library as IMDb.
        self._stub(monkeypatch, _FakeMdlResponse(200, "<html><body>redesigned</body></html>"))
        assert f._mdl_search_direct("Dear X") is None

    def test_network_error_is_unavailable(self, monkeypatch):
        self._stub(monkeypatch, ConnectionError("reset"))
        assert f._mdl_search_direct("Dear X") is None

    def test_curl_cffi_missing_is_unavailable(self):
        # Autouse module stub: _mdl_get returns None, as it does without curl_cffi.
        assert f._mdl_search_direct("Dear X") is None


class TestGetMdlRatingSources:
    def _kuryana(self, monkeypatch, status, body=None):
        calls = []
        def fake_get(url, timeout=15):
            calls.append(url)
            class _R:
                status_code = status
                def json(self_):
                    return body or {}
            return _R()
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())
        return calls

    def test_direct_match_wins_without_kuryana(self, monkeypatch):
        monkeypatch.setattr(f, "_mdl_get", lambda url: _FakeMdlResponse(200, _MDL_SEARCH_PAGE))
        calls = self._kuryana(monkeypatch, 403)
        assert f.get_mdl_rating("Dear X", year="2025") == ("8.1", "MDL")
        assert calls == []
        assert f._mdl_url_cache[f._provider_cache_key("Dear X", "2025")] == \
            "https://mydramalist.com/688265-dear-x"

    def test_direct_blocked_falls_back_to_kuryana(self, monkeypatch):
        monkeypatch.setattr(f, "_mdl_get", lambda url: _FakeMdlResponse(403))
        self._kuryana(monkeypatch, 200, {"results": {"dramas": [
            {"title": "Dear X", "year": "2025", "type": "Korean Drama",
             "rating": "8.0", "slug": "688265-dear-x"}]}})
        assert f.get_mdl_rating("Dear X", year="2025") == ("8.0", "MDL")

    def test_direct_no_results_with_kuryana_down_is_a_miss(self, monkeypatch):
        # MDL itself answered "no results" — a real miss, so return None (IMDb
        # fallback) rather than ProviderUnavailable, even though kuryana is down.
        monkeypatch.setattr(f, "_mdl_get", lambda url: _FakeMdlResponse(200, _MDL_NO_RESULTS_PAGE))
        self._kuryana(monkeypatch, 403)
        assert f.get_mdl_rating("XXYYZZ", year="2025") is None

    def test_everything_blocked_raises(self, monkeypatch):
        monkeypatch.setattr(f, "_mdl_get", lambda url: _FakeMdlResponse(403))
        self._kuryana(monkeypatch, 403)
        with pytest.raises(f.ProviderUnavailable):
            f.get_mdl_rating("Dear X", year="2025")


# ---------- MED-2: regenerate_shortcuts tiebreaker preserves classification ----------

class TestRegenerateShortcutsTiebreaker:
    """Regression: regenerate_shortcuts used to skip the env-vs-API tiebreaker
    that _process applies. A [MAL X.X] folder whose Sonarr seriesType went
    stale would lose its MyAnimeList.lnk on regen, then get a stray
    MyDramaList.lnk if the language env var also lied."""

    def test_mal_folder_keeps_anime_classification_via_tiebreaker(
            self, staging, patch_providers, monkeypatch):
        folder = os.path.join(staging, "Frieren (2023) [MAL 9.3]")
        os.makedirs(folder)
        fake_obj = {
            "id": 1, "imdbId": "tt2", "tvdbId": 999,
            "title": "Frieren (2023)", "year": 2023,
            "seriesType": "standard",   # ← env-fast-path would say non-anime
            "originalLanguage": {"name": "Japanese"},
        }
        monkeypatch.setattr(f, "get_object_by_path", lambda svc, p: fake_obj)
        monkeypatch.setattr(f, "_default_sweep_roots", lambda: [(staging, "sonarr")])
        patch_providers["api_says_anime"] = True   # API tiebreaker confirms anime
        rc = f.regenerate_shortcuts()
        assert rc == 0
        assert os.path.isfile(os.path.join(folder, "Links", "MyAnimeList.lnk")), (
            "Tiebreaker should have preserved anime classification → MyAnimeList.lnk created"
        )


# ---------- MED-4: --force preserves existing tooltip across icon wipe ----------

class TestReadDesktopIniInfoTip:
    def test_reads_existing_infotip(self, tmp_path):
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "desktop.ini").write_bytes(
            "[.ShellClassInfo]\r\nInfoTip=Some plot summary\r\n".encode("utf-16")
        )
        assert f._read_desktop_ini_infotip(str(folder)) == "Some plot summary"

    def test_returns_none_when_no_desktop_ini(self, tmp_path):
        folder = tmp_path / "show"
        folder.mkdir()
        assert f._read_desktop_ini_infotip(str(folder)) is None

    def test_returns_none_when_infotip_in_wrong_section(self, tmp_path):
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "desktop.ini").write_bytes(
            "[OtherSection]\r\nInfoTip=Wrong section\r\n".encode("utf-16")
        )
        assert f._read_desktop_ini_infotip(str(folder)) is None


class TestForceRebuildPreservesTooltip:
    def test_existing_infotip_restored_after_wipe(self, tmp_path, monkeypatch):
        # Real scenario: folder has a working tooltip, --force wipes desktop.ini,
        # the rebuild writes a fresh one with IconResource only (no InfoTip).
        # Without the restore, the tooltip is lost until the next webhook run
        # fetches a fresh plot.
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        ini = folder / "desktop.ini"
        ini.write_bytes(
            ("[.ShellClassInfo]\r\nIconResource=folder.ico,0\r\n"
             "InfoTip=User's old tooltip\r\n").encode("utf-16")
        )
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico({}))
        f.create_folder_icon(str(folder))
        text = ini.read_bytes().decode("utf-16")
        assert "InfoTip=User's old tooltip" in text, (
            "Pre-wipe tooltip should be restored after the desktop.ini rewrite"
        )
        assert "IconResource=folder.ico,0" in text, (
            "The IconResource line must still be present"
        )

    def test_no_tooltip_to_preserve_is_safe(self, tmp_path, monkeypatch):
        # Folder has IconResource but no InfoTip. Wipe + regenerate must not
        # invent a tooltip or crash trying to restore a None.
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "folder.jpg").write_bytes(b"poster")
        ini = folder / "desktop.ini"
        ini.write_bytes(
            "[.ShellClassInfo]\r\nIconResource=folder.ico,0\r\n".encode("utf-16")
        )
        monkeypatch.setattr(f, "ENABLE_CREATE_FOLDER_ICON", True)
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        monkeypatch.setattr(f, "FORCE_REBUILD", True)
        monkeypatch.setattr(f, "_build_folder_ico", _fake_build_writing_ico({}))
        f.create_folder_icon(str(folder))
        text = ini.read_bytes().decode("utf-16")
        assert "InfoTip=" not in text, "No tooltip should be invented from nothing"


# ==========================================================================
# Review fixes (this pass)
# ==========================================================================
from contextlib import contextmanager


# ---------- B1: --dry-run must not mutate via the merge branch ----------

class TestDryRunMerge:
    def test_dry_run_does_not_merge_existing_destination(self, staging, monkeypatch):
        # Regression: the merge branch (shutil.move/rmtree) used to run BEFORE
        # the DRY_RUN check, so a preview run could move files and delete the
        # source folder when the rated-name destination already existed.
        monkeypatch.setattr(f, "DRY_RUN", True)
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        open(os.path.join(old, "ep.mkv"), "w").write("keep")

        ret = f.rename_folder(old, "8.0", "IMDb")

        assert ret == new                       # predicts the destination
        assert os.path.isdir(old)               # source untouched
        assert os.path.isfile(os.path.join(old, "ep.mkv"))
        assert not os.path.isfile(os.path.join(new, "ep.mkv"))  # nothing moved


# ---------- B2: rating cache only written when the change commits ----------

class TestCacheCommitGating:
    def test_rolled_back_rename_does_not_cache(self, staging, make_series,
                                               patch_providers, monkeypatch, clear_env_vars):
        folder = make_series("Cache RB (2025) [IMDb 7.0]")
        patch_providers["mdl_rating"] = ("8.5", "MDL")
        patch_providers["sonarr_put_ok"] = False        # API rejects → rollback
        monkeypatch.setattr(f, "_rating_cache", {})
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "ttrb",
            "Sonarr_Series_Title": "Cache RB (2025)", "Sonarr_Series_Year": "2025",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)                     # rolled back to old name
        assert "ttrb" not in f._load_rating_cache()      # NOT cached → retried next sweep

    def test_committed_rename_is_cached(self, staging, make_series,
                                        patch_providers, monkeypatch, clear_env_vars):
        folder = make_series("Cache OK (2025) [IMDb 7.0]")
        patch_providers["mdl_rating"] = ("8.5", "MDL")
        patch_providers["sonarr_put_ok"] = True
        monkeypatch.setattr(f, "_rating_cache", {})
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "ttok",
            "Sonarr_Series_Title": "Cache OK (2025)", "Sonarr_Series_Year": "2025",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(os.path.join(staging, "Cache OK (2025) [MDL 8.5]"))
        assert "ttok" in f._load_rating_cache()


# ---------- B3: service outage is distinguished from "unknown folder" ----------

class TestServiceUnavailable:
    def test_get_object_raises_on_fetch_error(self, monkeypatch):
        class _S:
            @staticmethod
            def get(*a, **k):
                raise ConnectionError("down")
        monkeypatch.setattr(f, "http", lambda: _S())
        monkeypatch.setattr(f, "_library_cache", {})
        with pytest.raises(f.ServiceUnavailable):
            f.get_object_by_path("sonarr", r"D:\TV\Foo")

    def test_sweep_returns_nonzero_on_outage(self, staging, make_series, monkeypatch, tmp_path):
        make_series("Show A (2024)")
        make_series("Show B (2024)")
        def boom(svc, p):
            raise f.ServiceUnavailable("sonarr down")
        monkeypatch.setattr(f, "get_object_by_path", boom)
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(tmp_path / ".rating_cache.json"))
        rc = f.sweep_library([f"{staging}:sonarr"])
        assert rc == 1   # outage → non-zero, not a falsely-green "all unknown" run

    def test_manual_mode_returns_nonzero_on_outage(self, staging, make_series, monkeypatch):
        folder = make_series("Solo (2024)")
        def boom(svc, p):
            raise f.ServiceUnavailable("radarr down")
        monkeypatch.setattr(f, "get_object_by_path", boom)
        monkeypatch.setattr("sys.argv",
                            ["arr_finisher.py", "--service", "radarr", "--path", folder])
        rc = f.main()
        assert rc == 1


# ---------- B4: concurrent cache writers don't clobber each other ----------

class TestCacheConcurrentMerge:
    def test_save_merges_external_entries(self, monkeypatch, tmp_path):
        cache_path = tmp_path / ".rating_cache.json"
        # Simulate another process having already written an entry.
        cache_path.write_text(
            '{"tt_other":{"checked_at":"2026-01-01T00:00:00","rating":"5.0","source":"IMDb"}}')
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_path))
        monkeypatch.setattr(f, "_rating_cache", {})
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        f._rating_cache_set("tt_mine", "8.0", "IMDb")
        f._save_rating_cache()
        import json as _json
        merged = _json.loads(cache_path.read_text())
        assert "tt_mine" in merged    # our entry persisted
        assert "tt_other" in merged   # concurrent writer's entry preserved


# ---------- B5: --clear-cache respects --dry-run ----------

class TestClearCacheDryRun:
    def test_dry_run_keeps_file(self, monkeypatch, tmp_path):
        cache_path = tmp_path / ".rating_cache.json"
        cache_path.write_text("{}")
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(cache_path))
        monkeypatch.setattr(f, "DRY_RUN", True)
        assert f.clear_rating_cache() == 0
        assert cache_path.exists()


# ---------- B6: merge-incomplete must skip the API update/rollback dance ----------

class TestMergeIncompleteNoApiUpdate:
    def test_no_service_update_when_merge_incomplete(self, staging, make_series,
                                                     patch_providers, monkeypatch, clear_env_vars):
        old = make_series("Conflict (2024)", files=("ep.mkv",))
        new = old + " [IMDb 8.0]"
        os.makedirs(new)
        open(os.path.join(new, "ep.mkv"), "w").write("dest-version")   # forces merge-incomplete
        patch_providers["imdb_rating"] = "8.0"
        calls = {"n": 0}
        monkeypatch.setattr(f, "sonarr_update_path_via_put",
                            lambda *a, **k: calls.__setitem__("n", calls["n"] + 1) or True)
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "ttmi",
            "Sonarr_Series_Title": "Conflict (2024)", "Sonarr_Series_Year": "2024",
            "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(old)
        assert calls["n"] == 0          # no doomed API update / rollback attempted
        assert os.path.isdir(old)       # source left for manual resolution
        assert os.path.isdir(new)


# ---------- B7: failed desktop.ini write re-hides the original ----------

class TestTooltipAttrRestore:
    def test_failed_write_rehides_existing_ini(self, tmp_path, monkeypatch):
        monkeypatch.setattr(f, "ENABLE_SET_TOOLTIP", True)
        folder = tmp_path / "show"
        folder.mkdir()
        ini = folder / "desktop.ini"
        ini.write_bytes("[.ShellClassInfo]\r\nInfoTip=old\r\n".encode("utf-16"))

        def _boom(*a, **k):
            raise OSError("replace failed")
        monkeypatch.setattr(f.os, "replace", _boom)
        calls = []
        orig = f._set_file_attrs
        def spy(path, add=0, remove=0):
            calls.append((str(path), add, remove))
            return orig(path, add=add, remove=remove)
        monkeypatch.setattr(f, "_set_file_attrs", spy)

        f.set_folder_tooltip(str(folder), "new tip")   # must not raise
        rehide = [c for c in calls
                  if c[0] == str(ini)
                  and (c[1] & (f._FILE_ATTRIBUTE_SYSTEM | f._FILE_ATTRIBUTE_HIDDEN))]
        assert rehide, "desktop.ini should be re-hidden after a failed write"


# ---------- B8: slugify falls back to 'unknown' for empty results ----------

class TestSlugifyFallback:
    def test_non_ascii_title_returns_unknown(self):
        assert f.slugify("진격의 거인") == "unknown"
        assert f.slugify("!!!") == "unknown"

    def test_ascii_title_slugified(self):
        assert f.slugify("The Boys") == "the-boys"


# ---------- I3: OMDb 200+Response:False error bodies are not cached ----------

class TestOmdbErrorNotCached:
    def test_response_false_not_cached(self, monkeypatch):
        calls = {"n": 0}
        def fake_get(url, timeout=15):
            calls["n"] += 1
            class _R:
                status_code = 200
                def json(self_): return {"Response": "False", "Error": "Invalid API key!"}
            return _R()
        monkeypatch.setattr(f, "OMDB_API_KEY", "fake")
        monkeypatch.setattr(f, "_omdb_response_cache", {})
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())
        assert f._fetch_omdb("tt1") == {}
        assert f._fetch_omdb("tt1") == {}
        assert calls["n"] == 2   # transient error not cached → retried


# ---------- S3: non-numeric OMDb rating coerced to N/A ----------

class TestOmdbNonNumeric:
    def test_non_numeric_becomes_na(self, monkeypatch):
        monkeypatch.setattr(f, "_fetch_omdb", lambda _id: {"imdbRating": "high"})
        assert f.get_imdb_rating_from_omdb("tt1") == "N/A"

    def test_numeric_extracted(self, monkeypatch):
        monkeypatch.setattr(f, "_fetch_omdb", lambda _id: {"imdbRating": "8.6"})
        assert f.get_imdb_rating_from_omdb("tt1") == "8.6"


# ---------- S1: OpenSubtitles attributes.url constrained to its domain ----------

class TestOpenSubtitlesAllowlist:
    def test_host_allowlist(self):
        assert f._is_opensubtitles_url("https://www.opensubtitles.com/en/movies/x")
        assert f._is_opensubtitles_url("https://opensubtitles.com/x")
        assert not f._is_opensubtitles_url("https://evil.example/x")
        assert not f._is_opensubtitles_url("http://www.opensubtitles.com/x")   # not https
        assert not f._is_opensubtitles_url("https://opensubtitles.com.evil.net/x")

    def test_off_domain_api_url_falls_back(self, monkeypatch):
        monkeypatch.setattr(f, "OPENSUBTITLES_API_KEY", "fake")
        def fake_get(url, params=None, headers=None, timeout=20):
            class _R:
                status_code = 200
                def raise_for_status(self_): pass
                def json(self_):
                    return {"data": [{"attributes": {"url": "https://evil.example/phish"}}]}
            return _R()
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())
        url = f.get_opensubtitles_web_url("tt0111161", "movie")
        assert "evil.example" not in url
        assert "opensubtitles.com" in url   # fell back to a safe search URL


# ---------- D5: MDL year match tolerates +/-1 (matches MAL) ----------

class TestMdlYearTolerance:
    def test_year_off_by_one_still_matches(self, monkeypatch):
        def fake_get(url, timeout=15):
            class _R:
                status_code = 200
                def json(self_):
                    return {"results": {"dramas": [
                        {"title": "Some Drama", "year": "2025", "type": "Korean Drama",
                         "rating": "8.0", "slug": "1-some-drama"}]}}
            return _R()
        monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(fake_get)})())
        # Requested 2024, MDL lists 2025 — within +/-1, so a low-similarity title
        # is still accepted (old exact-match logic would have rejected it).
        assert f.get_mdl_rating("Totally Different Title", year="2024") == ("8.0", "MDL")


# ---------- D1: merge-path renames are counted by _EventCounter ----------

class TestMergeRenameCounted:
    def test_merge_complete_logs_renamed(self, staging):
        import logging as _logging
        old = os.path.join(staging, "Show (2024)")
        new = os.path.join(staging, "Show (2024) [IMDb 8.0]")
        os.makedirs(old); os.makedirs(new)
        open(os.path.join(old, "ep.mkv"), "w").write("x")   # clean merge, source removed
        counter = f._EventCounter()
        logger = _logging.getLogger(f.LOGGER_NAME)
        logger.addHandler(counter)
        try:
            f.rename_folder(old, "8.0", "IMDb")
        finally:
            logger.removeHandler(counter)
        assert counter.counts["renamed"] == 1


# ---------- D3 / I2: sweep --force-refresh re-rates a fresh-cached folder ----------

class TestSweepForceRefresh:
    def test_force_refresh_reprocesses_fresh_folder(self, staging, make_series,
                                                    patch_providers, monkeypatch, tmp_path):
        import time as _t
        folder = make_series("Boys (2019) [IMDb 8.0]")
        patch_providers["imdb_rating"] = "8.6"
        fake_obj = {"id": 1, "imdbId": "ttforce", "tvdbId": 1, "title": "Boys (2019)",
                    "year": 2019, "originalLanguage": {"name": "English"}, "seriesType": "standard"}
        monkeypatch.setattr(f, "get_object_by_path", lambda svc, p: fake_obj)
        monkeypatch.setattr(f, "RATING_CACHE_PATH", str(tmp_path / ".rating_cache.json"))
        monkeypatch.setattr(f, "_rating_cache",
                            {"ttforce": {"checked_at": _t.time(), "rating": "8.0", "source": "IMDb"}})
        monkeypatch.setattr(f, "_rating_cache_dirty_keys", set())
        before_fn = f._rating_cache_is_fresh

        # Fresh cache + no force → skipped, folder not renamed.
        assert f.sweep_library([f"{staging}:sonarr"], force_refresh=False) == 0
        assert os.path.isdir(folder)

        # force_refresh → re-rated despite fresh cache.
        assert f.sweep_library([f"{staging}:sonarr"], force_refresh=True) == 0
        assert os.path.isdir(os.path.join(staging, "Boys (2019) [IMDb 8.6]"))
        # The freshness function is threaded as a param now — never swapped out.
        assert f._rating_cache_is_fresh is before_fn


# ---------- I2: Radarr end-to-end flow ----------

class TestRadarrProcess:
    def test_movie_renamed_with_letterboxd_trakt_and_simkl(self, staging, make_series,
                                                           patch_providers, clear_env_vars,
                                                           monkeypatch):
        folder = make_series("Inception (2010)", files=("movie.mkv",))
        shortcuts = {}
        monkeypatch.setattr(
            f, "_write_lnk",
            lambda path, target, name: shortcuts.__setitem__(os.path.basename(path), target))
        patch_providers["imdb_rating"] = "8.8"
        os.environ.update({
            "Radarr_Movie_Id": "10", "Radarr_Movie_ImdbId": "ttincept",
            "Radarr_Movie_TmdbId": "27205", "Radarr_Movie_Title": "Inception (2010)",
            "Radarr_Movie_Year": "2010", "Radarr_Movie_OriginalLanguage": "English",
        })
        f.process_radarr(folder)
        new = folder + " [IMDb 8.8]"
        assert os.path.isdir(new)
        assert "Letterboxd.lnk" in shortcuts
        assert "Trakt.lnk" in shortcuts
        assert "Simkl.lnk" in shortcuts
        assert "TVTime.lnk" not in shortcuts


# ---------- I2: rollback double-failure (the desync audit trail) ----------

class TestRollbackDoubleFailure:
    def test_double_failure_writes_fail_marker(self, tmp_path, monkeypatch):
        marker = tmp_path / ".rollbacks.log"
        monkeypatch.setattr(f, "_ROLLBACK_MARKER_PATH", str(marker))
        monkeypatch.setattr(f, "DRY_RUN", False)
        def _boom(*a, **k):
            raise OSError("rename back failed")
        monkeypatch.setattr(f.os, "rename", _boom)
        assert f.rollback_rename(r"C:\new", r"C:\old") is False
        assert marker.exists()
        assert "FAIL" in marker.read_text(encoding="utf-8")

    def test_dry_run_does_not_touch_disk(self, monkeypatch):
        monkeypatch.setattr(f, "DRY_RUN", True)
        called = {"n": 0}
        monkeypatch.setattr(f.os, "rename", lambda *a, **k: called.__setitem__("n", called["n"] + 1))
        assert f.rollback_rename(r"C:\new", r"C:\old") is True
        assert called["n"] == 0


# ---------- I2: _is_safe_url enforced end-to-end in the generated VBS ----------

class TestSubtitleVbsInjectionGuard:
    def test_malicious_provider_urls_replaced(self, tmp_path, monkeypatch):
        folder = tmp_path / "show"
        folder.mkdir()
        monkeypatch.setattr(f, "get_subdl_web_url",
                            lambda *a, **k: 'https://evil/" & CreateObject("x")')
        monkeypatch.setattr(f, "get_opensubtitles_web_url",
                            lambda *a, **k: "https://evil/\ninjected")
        f.create_shortcuts("radarr", str(folder), "tt0111161", "123", "Show",
                           is_korean=False, is_anime=False, year="2010")
        vbs = (folder / "Links" / "Subtitle.vbs").read_text(encoding="utf-8")
        assert '& CreateObject("x")' not in vbs        # quote-breakout payload gone
        assert "injected" not in vbs                   # newline-injection payload gone
        assert "subdl.com/search/tt0111161" in vbs     # safe fallback substituted


# ---------- I2: _fs_lock contention + the _process skip ----------

class TestFsLock:
    def test_second_acquire_blocked(self):
        with f._fs_lock("af_test_key", retries=1, wait_s=0) as a:
            assert a is True
            with f._fs_lock("af_test_key", retries=1, wait_s=0) as b:
                assert b is False

    def test_stale_lock_reclaimed(self, monkeypatch, tmp_path):
        monkeypatch.setenv("TEMP", str(tmp_path))
        lockdir = tmp_path / "arr_finisher_lock_afstale"
        lockdir.mkdir()
        old = os.stat(str(lockdir)).st_mtime - (f._FS_LOCK_STALE_SECS + 100)
        os.utime(str(lockdir), (old, old))
        with f._fs_lock("afstale", retries=2, wait_s=0) as a:
            assert a is True   # stale lock reclaimed

    def test_process_skips_when_lock_held(self, staging, make_series,
                                          patch_providers, monkeypatch, clear_env_vars):
        folder = make_series("Locked (2024)")
        patch_providers["imdb_rating"] = "8.0"
        @contextmanager
        def fake_lock(key, retries=6, wait_s=0.5):
            yield False
        monkeypatch.setattr(f, "_fs_lock", fake_lock)
        renames = {"n": 0}
        monkeypatch.setattr(f, "rename_folder",
                            lambda *a, **k: renames.__setitem__("n", renames["n"] + 1) or a[0])
        os.environ.update({
            "Sonarr_Series_Id": "1", "Sonarr_Series_ImdbId": "tt1",
            "Sonarr_Series_Title": "Locked (2024)", "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        assert renames["n"] == 0       # lock held → no work
        assert os.path.isdir(folder)


# ---------- I2: get_object_by_path real normalizer ----------

class TestGetObjectByPath:
    def test_matches_case_and_slash_insensitively(self, monkeypatch):
        monkeypatch.setattr(f, "_library_cache", {"sonarr": [{"path": "D:/TV Shows/The Boys", "id": 7}]})
        got = f.get_object_by_path("sonarr", r"D:\tv shows\THE BOYS")
        assert got and got["id"] == 7

    def test_trailing_slash_matches(self, monkeypatch):
        monkeypatch.setattr(f, "_library_cache", {"sonarr": [{"path": r"D:\TV\Foo", "id": 1}]})
        assert f.get_object_by_path("sonarr", "D:\\TV\\Foo\\")["id"] == 1

    def test_near_miss_returns_none(self, monkeypatch):
        monkeypatch.setattr(f, "_library_cache", {"sonarr": [{"path": r"D:\TV\The Boys", "id": 1}]})
        assert f.get_object_by_path("sonarr", r"D:\TV\The Boys of Summer") is None


# ---------- I2: _sweep_one restores env vars in its finally ----------

class TestSweepOneEnvRestore:
    def test_restores_preexisting_and_pops_new(self, staging, make_series,
                                               patch_providers, monkeypatch, clear_env_vars):
        folder = make_series("EnvTest (2020)")
        patch_providers["imdb_rating"] = "7.0"
        os.environ["Sonarr_Series_Title"] = "SENTINEL"     # pre-existing
        os.environ.pop("Sonarr_Series_TvdbId", None)        # ensure absent
        fake_obj = {"id": 5, "imdbId": "tt5", "tvdbId": 99, "title": "EnvTest",
                    "year": 2020, "originalLanguage": {"name": "English"}, "seriesType": "standard"}
        monkeypatch.setattr(f, "get_object_by_path", lambda svc, p: fake_obj)
        f._sweep_one("sonarr", folder)
        assert os.environ.get("Sonarr_Series_Title") == "SENTINEL"   # restored
        assert "Sonarr_Series_TvdbId" not in os.environ             # popped


# ---------- F1: --check-rollbacks scans .rollbacks.log ----------

class TestCheckRollbacks:
    def test_no_file_is_clean(self, monkeypatch, tmp_path):
        monkeypatch.setattr(f, "_ROLLBACK_MARKER_PATH", str(tmp_path / ".rollbacks.log"))
        assert f.check_rollbacks() == 0

    def test_fail_entries_flagged(self, monkeypatch, tmp_path):
        p = tmp_path / ".rollbacks.log"
        p.write_text("[2026-01-01 00:00:00] OK   a -> b (API refused rename)\n"
                     "[2026-01-02 00:00:00] FAIL disk=x service_expects=y err=z\n",
                     encoding="utf-8")
        monkeypatch.setattr(f, "_ROLLBACK_MARKER_PATH", str(p))
        assert f.check_rollbacks() == 1

    def test_only_ok_entries_is_clean(self, monkeypatch, tmp_path):
        p = tmp_path / ".rollbacks.log"
        p.write_text("[2026-01-01 00:00:00] OK   a -> b (API refused rename)\n", encoding="utf-8")
        monkeypatch.setattr(f, "_ROLLBACK_MARKER_PATH", str(p))
        assert f.check_rollbacks() == 0


# ---------- F2: ENABLE_HIDE_METADATA hides .nfo + artwork sidecars ----------

class TestHideMetadata:
    def test_hides_nfo_and_artwork_not_media(self, tmp_path, monkeypatch):
        folder = tmp_path / "show"
        folder.mkdir()
        (folder / "movie.nfo").write_text("x")
        (folder / "movie-fanart.jpg").write_bytes(b"x")
        (folder / "S01E01.mkv").write_bytes(b"x")
        hidden = []
        def spy(path, add=0, remove=0):
            if add & f._FILE_ATTRIBUTE_HIDDEN:
                hidden.append(os.path.basename(str(path)))
            return True
        monkeypatch.setattr(f, "_set_file_attrs", spy)
        f._hide_metadata_files(str(folder))
        assert "movie.nfo" in hidden
        assert "movie-fanart.jpg" in hidden
        assert "S01E01.mkv" not in hidden


# ---------- I2: validate_config distinguishes its two return codes ----------

class TestValidateConfigReturnCode:
    def _stub_healthy(self, monkeypatch):
        for k in ("SONARR_API_KEY", "RADARR_API_KEY", "OMDB_API_KEY",
                  "SUBDL_API_KEY", "OPENSUBTITLES_API_KEY"):
            monkeypatch.setattr(f, k, "set")
            monkeypatch.setenv(k, "set")
        monkeypatch.setattr(f, "HAS_WIN32COM", True)
        monkeypatch.setattr(f, "_pillow_available", lambda: True)
        monkeypatch.setattr(f, "get_imdb_rating_from_graphql", lambda _id: "9.0")
        monkeypatch.setattr(f, "get_imdb_rating_from_dataset", lambda _id: "9.0")

        class _R:
            status_code = 200
            # Body satisfies both OMDb (Response) and AniList (data.Media.meanScore).
            def json(self_): return {"Response": "True", "data": {"Media": {"meanScore": 90}}}
            def raise_for_status(self_): pass
        monkeypatch.setattr(f, "http",
                            lambda: type("S", (), {"get": staticmethod(lambda *a, **k: _R()),
                                                   "post": staticmethod(lambda *a, **k: _R())})())
        monkeypatch.setattr(f, "_mdl_get", lambda url: _R())

    def test_all_healthy_returns_zero(self, monkeypatch):
        self._stub_healthy(monkeypatch)
        assert f.validate_config() == 0

    def test_missing_key_returns_one(self, monkeypatch):
        self._stub_healthy(monkeypatch)
        monkeypatch.setattr(f, "OMDB_API_KEY", "")
        monkeypatch.delenv("OMDB_API_KEY", raising=False)
        assert f.validate_config() == 1


# ---------- Rating-as-Date-created (Explorer sort-by-rating) ----------

class TestRatingDateStamp:
    def test_parse_rating_value_variants(self):
        assert f._parse_rating_value("2046 (2004) [IMDb 7.4]") == 7.4
        assert f._parse_rating_value("Redline (2010) [MAL 8.3]") == 8.3
        assert f._parse_rating_value("Reverse (2026) [MDL 7.5]") == 7.5
        assert f._parse_rating_value("Whole (2024) [IMDb 8]") == 8.0

    def test_parse_rating_value_no_suffix(self):
        assert f._parse_rating_value("Forrest Gump (1994)") is None
        assert f._parse_rating_value("Show [Season 1]") is None
        assert f._parse_rating_value("") is None

    def test_rating_to_datetime_monotonic(self):
        # Higher rating must map to a later date — that's what makes the
        # Date-created column sort by rating.
        assert f._rating_to_datetime(8.8) > f._rating_to_datetime(7.4)
        assert f._rating_to_datetime(10.0) > f._rating_to_datetime(0.0)

    @pytest.mark.skipif(os.name != "nt", reason="creation time is Windows-only")
    def test_set_creation_time_roundtrip(self, tmp_path):
        from datetime import datetime, timezone
        folder = tmp_path / "Movie (2020) [IMDb 7.7]"
        folder.mkdir()
        dt = f._rating_to_datetime(7.7)
        assert f._set_creation_time(str(folder), dt) is True
        got = os.path.getctime(str(folder))               # POSIX seconds, UTC-based
        expected = dt.replace(tzinfo=timezone.utc).timestamp()
        assert abs(got - expected) < 5                     # we treat dt as UTC

    @pytest.mark.skipif(os.name != "nt", reason="creation time is Windows-only")
    def test_stamp_rating_dates_orders_by_rating(self, tmp_path):
        root = tmp_path / "Movies"
        root.mkdir()
        low = root / "Low (2001) [IMDb 6.0]"; low.mkdir()
        high = root / "High (2002) [IMDb 9.0]"; high.mkdir()
        plain = root / "Plain (2003)"; plain.mkdir()       # no rating -> skipped
        assert f.stamp_rating_dates([f"{root}:radarr"]) == 0
        # The whole point: highest-rated folder gets the latest Date created.
        assert os.path.getctime(str(high)) > os.path.getctime(str(low))

    def test_stamp_rating_dates_dry_run_no_write(self, tmp_path, monkeypatch):
        root = tmp_path / "Movies"
        root.mkdir()
        m = root / "Foo (2001) [IMDb 6.0]"; m.mkdir()
        monkeypatch.setattr(f, "DRY_RUN", True)
        called = []
        monkeypatch.setattr(f, "_set_creation_time", lambda *a, **k: called.append(a) or True)
        assert f.stamp_rating_dates([f"{root}:radarr"]) == 0
        assert called == []                                # dry run touches nothing

    @pytest.mark.skipif(os.name != "nt", reason="creation time is Windows-only")
    def test_daily_rating_change_restamps_date(self, staging, make_series, patch_providers, clear_env_vars):
        """The nightly sweep renames a folder when its rating changes; the same
        pass must re-stamp the creation date so it tracks the new rating."""
        from datetime import timezone
        folder = make_series("Reverse (2026) [IMDb 7.2]")
        f._set_creation_time(folder, f._rating_to_datetime(7.2))   # prior stamp
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        os.environ.update({
            "Sonarr_Series_Id": "70", "Sonarr_Series_ImdbId": "tt70",
            "Sonarr_Series_Title": "Reverse (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        new_folder = os.path.join(staging, "Reverse (2026) [MDL 7.5]")
        assert os.path.isdir(new_folder)
        got = os.path.getctime(new_folder)
        expected = f._rating_to_datetime(7.5).replace(tzinfo=timezone.utc).timestamp()
        assert abs(got - expected) < 5                     # re-stamped to 7.5's date

    @pytest.mark.skipif(os.name != "nt", reason="creation time is Windows-only")
    def test_sweep_stamps_cache_fresh_folder(self, staging, make_series, patch_providers, monkeypatch):
        """A rated, cache-fresh folder is skipped for the (networked) rating
        re-fetch — but the sweep must still sync its offline date stamp, or a
        folder rated before it was ever stamped stays mis-sorted until its cache
        expires (the Sparks-of-Tomorrow gap)."""
        import time
        from datetime import timezone
        folder = make_series("Sparks (2026) [IMDb 8.9]")   # rated, real (today) ctime
        monkeypatch.setattr(f, "RATING_ONLY", True)
        monkeypatch.setattr(f, "_rating_cache",
                            {"tt89": {"checked_at": time.time(), "rating": "8.9", "source": "IMDb"}})
        os.environ.update({
            "Sonarr_Series_Id": "89", "Sonarr_Series_ImdbId": "tt89",
            "Sonarr_Series_Title": "Sparks (2026)", "Sonarr_Series_Year": "2026",
            "Sonarr_OriginalLanguage": "English",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)                        # skipped, not renamed
        got = os.path.getctime(folder)
        expected = f._rating_to_datetime(8.9).replace(tzinfo=timezone.utc).timestamp()
        assert abs(got - expected) < 5                      # stamped despite the skip

    @pytest.mark.skipif(os.name != "nt", reason="creation time is Windows-only")
    def test_rollback_keeps_old_creation_date(self, staging, make_series, patch_providers, clear_env_vars):
        """On a rolled-back rename (API rejects the path change) the folder keeps
        its old name AND its old date — the stamp is gated on `committed`."""
        from datetime import timezone
        folder = make_series("Rollback Test (2025)")
        f._set_creation_time(folder, f._rating_to_datetime(2.0))   # sentinel
        patch_providers["mdl_rating"] = ("7.5", "MDL")
        patch_providers["sonarr_put_ok"] = False                   # force rollback
        os.environ.update({
            "Sonarr_Series_Id": "71", "Sonarr_Series_ImdbId": "tt71",
            "Sonarr_Series_Title": "Rollback Test (2025)", "Sonarr_Series_Year": "2025",
            "Sonarr_OriginalLanguage": "Korean",
        })
        f.process_sonarr(folder)
        assert os.path.isdir(folder)                               # reverted
        got = os.path.getctime(folder)
        sentinel = f._rating_to_datetime(2.0).replace(tzinfo=timezone.utc).timestamp()
        assert abs(got - sentinel) < 5                             # date untouched


# ---------- Anime resolution: Fribb ID map -> MAL id -> live score ----------

def _http_get(monkeypatch, status, body):
    r = type("R", (), {"status_code": status, "json": staticmethod(lambda: body)})()
    monkeypatch.setattr(f, "http", lambda: type("S", (), {"get": staticmethod(lambda *a, **k: r)})())

def _http_post(monkeypatch, status, body):
    r = type("R", (), {"status_code": status, "json": staticmethod(lambda: body)})()
    monkeypatch.setattr(f, "http", lambda: type("S", (), {"post": staticmethod(lambda *a, **k: r)})())


class TestAnimeIdMap:
    """Deterministic tvdb/tmdb/imdb -> MAL id via the Fribb map (no title search)."""
    FAKE = [
        {"mal_id": 52991, "tvdb_id": 424536, "imdb_id": ["tt22248376"], "type": "TV", "season": {"tvdb": 1}},
        {"mal_id": 100, "tvdb_id": 70350, "type": "TV", "season": {"tvdb": 1}},     # canonical S1
        {"mal_id": 200, "tvdb_id": 70350, "type": "OVA", "season": {"tvdb": 2}},
        {"mal_id": 300, "tvdb_id": 70350, "type": "TV", "season": {"tvdb": 2}},
        # themoviedb_id.movie is a LIST in real Fribb data — must key on the int, not "[id]".
        {"mal_id": 9999, "themoviedb_id": {"movie": [12345]}, "imdb_id": ["tt9999999"], "type": "MOVIE"},
        # season-0 special sharing a tvdb id with the S1 TV entry (must NOT win).
        {"mal_id": 49, "tvdb_id": 78920, "type": "OVA", "season": {"tvdb": 0}},
        {"mal_id": 303, "tvdb_id": 78920, "type": "TV", "season": {"tvdb": 1}},
    ]
    def _inject(self, monkeypatch):
        monkeypatch.setattr(f, "_anime_map", f._build_anime_map(self.FAKE))

    def test_single_tvdb_resolves(self, monkeypatch):
        self._inject(monkeypatch)
        assert f._resolve_mal_id("sonarr", "424536") == 52991

    def test_multicour_picks_primary_s1_tv(self, monkeypatch):
        self._inject(monkeypatch)                              # 70350 -> {100(S1 TV),200(OVA),300(S2 TV)}
        assert f._resolve_mal_id("sonarr", "70350") == 100

    def test_season0_special_does_not_outrank_s1_tv(self, monkeypatch):
        self._inject(monkeypatch)                              # 78920 -> {49(S0 OVA), 303(S1 TV)}
        assert f._resolve_mal_id("sonarr", "78920") == 303

    def test_radarr_movie_by_tmdb(self, monkeypatch):
        self._inject(monkeypatch)                              # real list form {"movie": [12345]}
        assert f._resolve_mal_id("radarr", "12345") == 9999

    def test_imdb_secondary_anchor(self, monkeypatch):
        self._inject(monkeypatch)
        assert f._resolve_mal_id("sonarr", "000", imdb_id="tt22248376") == 52991

    def test_no_hit_returns_none(self, monkeypatch):
        self._inject(monkeypatch)
        assert f._resolve_mal_id("sonarr", "000") is None

    def test_empty_map_returns_none(self, monkeypatch):
        monkeypatch.setattr(f, "_anime_map", {})
        assert f._resolve_mal_id("sonarr", "424536") is None

    def test_no_id_skips_map_load(self, monkeypatch):
        def boom():
            raise AssertionError("must not download/load the map when no id was supplied")
        monkeypatch.setattr(f, "_load_anime_map", boom)
        assert f._resolve_mal_id(None, None, None) is None


class TestMalDetails:
    def test_none_without_client_id(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "")
        assert f.get_mal_details(52991) is None

    def test_returns_mean_and_title(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 200, {"id": 52991, "mean": 9.26, "title": "Sousou no Frieren"})
        d = f.get_mal_details(52991)
        assert d["mean"] == 9.26 and d["title"] == "Sousou no Frieren"

    def test_non_200_returns_none(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 404, {})
        assert f.get_mal_details(52991) is None

    def test_missing_mean_kept_as_none(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 200, {"id": 52991, "title": "X"})   # no "mean"
        d = f.get_mal_details(52991)
        assert d["mean"] is None and d["title"] == "X"


class TestAnilistMedia:
    def test_meanscore_scaled_and_title(self, monkeypatch):
        _http_post(monkeypatch, 200, {"data": {"Media": {"meanScore": 91, "title": {"romaji": "Sousou no Frieren"}}}})
        assert f._anilist_media(52991) == (9.1, "Sousou no Frieren")

    def test_non_200_returns_none_pair(self, monkeypatch):
        _http_post(monkeypatch, 500, {})
        assert f._anilist_media(52991) == (None, None)

    def test_null_score_still_returns_title(self, monkeypatch):
        _http_post(monkeypatch, 200, {"data": {"Media": {"meanScore": None, "title": {"romaji": "X"}}}})
        assert f._anilist_media(52991) == (None, "X")

    def test_no_mal_id_returns_none_pair(self):
        assert f._anilist_media(None) == (None, None)


class TestMalSearchFallback:
    def test_match_returns_id_and_title(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 200, {"data": [{"node": {
            "id": 52991, "title": "Frieren", "start_date": "2023-09-29"}}]})
        assert f._mal_search_id("Frieren", "2023") == (52991, "Frieren")

    def test_no_confident_match_returns_none(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 200, {"data": [{"node": {
            "id": 1, "title": "Totally Different Show", "start_date": "1999"}}]})
        assert f._mal_search_id("Frieren", "2023") == (None, None)

    def test_5xx_raises_provider_unavailable(self, monkeypatch):
        monkeypatch.setattr(f, "MAL_CLIENT_ID", "cid")
        _http_get(monkeypatch, 503, {})
        with pytest.raises(f.ProviderUnavailable):
            f._mal_search_id("Frieren", "2023")


class TestGetMalRatingResolver:
    """The orchestration: id-map -> search fallback -> MAL score -> AniList fallback."""
    def test_id_map_then_mal_score(self, monkeypatch, clear_env_vars):
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: {"mean": 9.26, "title": "Sousou no Frieren"})
        assert f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="424536") == ("9.3", "MAL")

    def test_falls_back_to_search_on_map_miss(self, monkeypatch, clear_env_vars):
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: None)
        monkeypatch.setattr(f, "_mal_search_id", lambda t, y=None: (52991, "Sousou no Frieren"))
        monkeypatch.setattr(f, "get_mal_details", lambda mid: {"mean": 9.2, "title": "Sousou no Frieren"})
        assert f.get_mal_rating("Frieren", "2023") == ("9.2", "MAL")

    def test_anilist_fallback_when_mal_has_no_score(self, monkeypatch, clear_env_vars):
        # MAL reachable but this id has no mean -> AniList supplies the score.
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: {"mean": None, "title": "X"})
        monkeypatch.setattr(f, "_anilist_media", lambda mid: (9.1, "Sousou no Frieren"))
        assert f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="1") == ("9.1", "MAL")

    def test_reachable_but_unscored_returns_none(self, monkeypatch, clear_env_vars):
        # BUG-2 regression: MAL answered (dict) with mean=null and AniList has none
        # -> genuinely unscored -> return None so the caller falls back to IMDb,
        # NOT ProviderUnavailable (which would leave the folder unrated forever).
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: {"mean": None, "title": "X"})
        monkeypatch.setattr(f, "_anilist_media", lambda mid: (None, None))
        assert f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="1") is None

    def test_mal_unreachable_raises_provider_unavailable(self, monkeypatch, clear_env_vars):
        # MAL details unreachable (None) + AniList none -> transient outage -> keep existing.
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: None)
        monkeypatch.setattr(f, "_anilist_media", lambda mid: (None, None))
        with pytest.raises(f.ProviderUnavailable):
            f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="1")

    def test_no_match_returns_none(self, monkeypatch, clear_env_vars):
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: None)
        monkeypatch.setattr(f, "_mal_search_id", lambda t, y=None: (None, None))
        assert f.get_mal_rating("Whatever", "2023") is None

    def test_anilist_title_cached_when_mal_details_missing(self, monkeypatch, clear_env_vars):
        # BUG-5 regression: MAL details unavailable but AniList scores it -> use AniList's romaji title.
        f._mal_title_cache.pop(f._provider_cache_key("Frieren", "2023"), None)
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: None)
        monkeypatch.setattr(f, "_anilist_media", lambda mid: (9.1, "Sousou no Frieren"))
        assert f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="1") == ("9.1", "MAL")
        assert f._mal_title_cache.get(f._provider_cache_key("Frieren", "2023")) == "Sousou no Frieren"

    def test_caches_original_title_for_twitter(self, monkeypatch, clear_env_vars):
        f._mal_title_cache.pop(f._provider_cache_key("Frieren", "2023"), None)
        monkeypatch.setattr(f, "_resolve_mal_id", lambda *a, **k: 52991)
        monkeypatch.setattr(f, "get_mal_details", lambda mid: {"mean": 9.3, "title": "Sousou no Frieren"})
        f.get_mal_rating("Frieren", "2023", service="sonarr", other_id="1")
        assert f._mal_title_cache.get(f._provider_cache_key("Frieren", "2023")) == "Sousou no Frieren"
