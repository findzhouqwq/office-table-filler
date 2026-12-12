import json
import os
import shutil
import stat
import tempfile
import unittest

from app.core.safeio import (atomic_write, backup_file, replace_with_retry,
                             save_with_backup, write_json)


class SafeIoTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_safeio_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _path(self, name):
        return os.path.join(self.tmp, name)

    def _write(self, path, text):
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)

    def test_backup_creates_copy(self):
        path = self._path("report.xlsx")
        self._write(path, "original")
        backup = backup_file(path)
        self.assertTrue(os.path.isfile(backup))
        self.assertNotEqual(os.path.abspath(backup), os.path.abspath(path))
        with open(backup, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "original")

    def test_backup_missing_file_returns_empty(self):
        self.assertEqual(backup_file(self._path("missing.xlsx")), "")

    def test_atomic_write_replaces_content(self):
        path = self._path("data.txt")
        atomic_write(path, lambda tmp: self._write(tmp, "new"))
        with open(path, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "new")
        leftovers = [n for n in os.listdir(self.tmp) if n.startswith(".tablefiller-")]
        self.assertEqual(leftovers, [])

    def test_failed_write_keeps_original(self):
        path = self._path("data.txt")
        self._write(path, "original")

        def failing(tmp):
            self._write(tmp, "partial")
            raise RuntimeError("boom")

        with self.assertRaises(RuntimeError):
            atomic_write(path, failing)
        with open(path, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "original")
        leftovers = [n for n in os.listdir(self.tmp) if n.startswith(".tablefiller-")]
        self.assertEqual(leftovers, [])

    def test_save_with_backup_returns_paths(self):
        path = self._path("book.xlsx")
        self._write(path, "v1")
        target, backup = save_with_backup(
            path, lambda tmp: self._write(tmp, "v2"))
        self.assertEqual(os.path.abspath(target), os.path.abspath(path))
        self.assertTrue(os.path.isfile(backup))
        with open(path, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "v2")

    def test_write_json_roundtrip(self):
        path = self._path("tpl.json")
        write_json(path, {"姓名": "张三", "n": 1})
        with open(path, encoding="utf-8") as fh:
            self.assertEqual(json.load(fh), {"姓名": "张三", "n": 1})


class ReplaceRetryTests(unittest.TestCase):
    """A transient Windows lock must not fail the save."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_retry_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _write(self, path, text):
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)

    def test_atomic_write_survives_a_transient_lock(self):
        import app.core.safeio as safeio

        target = os.path.join(self.tmp, "book.xlsx")
        self._write(target, "v1")

        real_replace = safeio.os.replace
        calls = {"n": 0}

        def flaky_replace(src, dst):
            # Antivirus / the indexer holding the file for a few milliseconds.
            calls["n"] += 1
            if calls["n"] <= 2:
                raise PermissionError(13, "Permission denied", dst)
            return real_replace(src, dst)

        safeio.os.replace = flaky_replace
        try:
            atomic_write(target, lambda tmp: self._write(tmp, "v2"))
        finally:
            safeio.os.replace = real_replace

        self.assertGreaterEqual(calls["n"], 3)
        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "v2")
        leftovers = [n for n in os.listdir(self.tmp) if n.startswith(".tablefiller-")]
        self.assertEqual(leftovers, [])

    def test_replace_with_retry_clears_readonly_target(self):
        target = os.path.join(self.tmp, "readonly.xlsx")
        self._write(target, "old")
        os.chmod(target, os.stat(target).st_mode & ~0o222)
        source = os.path.join(self.tmp, "new.xlsx")
        self._write(source, "new")

        replace_with_retry(source, target)

        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "new")

    def test_replace_with_retry_gives_up_and_keeps_original(self):
        target = os.path.join(self.tmp, "locked.xlsx")
        self._write(target, "original")
        source = os.path.join(self.tmp, "payload.xlsx")
        self._write(source, "payload")

        import app.core.safeio as safeio

        real_replace = safeio.os.replace

        def always_locked(src, dst):
            raise PermissionError(13, "Permission denied", dst)

        safeio.os.replace = always_locked
        try:
            with self.assertRaises(PermissionError):
                replace_with_retry(source, target)
        finally:
            safeio.os.replace = real_replace

        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "original")
        self.assertTrue(os.path.isfile(source))


class BackupFallbackTests(unittest.TestCase):
    """A protected target folder must not abort the save."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_fallback_")
        self.backup_root = os.path.join(self.tmp, "backups")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _write(self, path, text):
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)

    def test_backup_falls_back_when_target_folder_fails(self):
        src = os.path.join(self.tmp, "book.xlsx")
        self._write(src, "original")

        import app.core.safeio as safeio

        real_copy = safeio.shutil.copy2

        def flaky_copy(from_path, to_path, *args, **kwargs):
            # Refuse anything written next to the source, emulate CFA.
            if os.path.dirname(os.path.abspath(to_path)) == os.path.dirname(src):
                raise PermissionError(13, "Permission denied", to_path)
            return real_copy(from_path, to_path, *args, **kwargs)

        original_default = safeio.default_backup_dir
        safeio.shutil.copy2 = flaky_copy
        safeio.default_backup_dir = lambda: self.backup_root
        try:
            backup = safeio.backup_file(src)
        finally:
            safeio.shutil.copy2 = real_copy
            safeio.default_backup_dir = original_default

        self.assertTrue(backup.startswith(self.backup_root))
        self.assertTrue(os.path.isfile(backup))

    def test_save_with_backup_survives_backup_failure(self):
        path = os.path.join(self.tmp, "book.xlsx")
        self._write(path, "v1")
        warnings: list[str] = []

        import app.core.safeio as safeio

        real_backup = safeio.backup_file
        safeio.backup_file = lambda *a, **k: (_ for _ in ()).throw(
            PermissionError(13, "Permission denied"))
        try:
            target, backup = safeio.save_with_backup(
                path, lambda tmp: self._write(tmp, "v2"), warnings=warnings)
        finally:
            safeio.backup_file = real_backup

        self.assertEqual(backup, "")
        self.assertEqual(len(warnings), 1)
        self.assertIn("备份", warnings[0])
        with open(path, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "v2")

    def test_atomic_write_falls_back_off_folder(self):
        target = os.path.join(self.tmp, "guarded", "out.txt")
        os.makedirs(os.path.dirname(target))

        import app.core.safeio as safeio

        real_probe = safeio.probe_cache
        safeio.probe_cache = lambda directory: False
        try:
            safeio.atomic_write(target, lambda tmp: self._write(tmp, "payload"))
        finally:
            safeio.probe_cache = real_probe

        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "payload")

    def test_write_probe_uses_fast_open(self):
        """The probe must not use tempfile.mkstemp (it can hang when blocked)."""
        from app.core.safeio import _write_probe

        self.assertTrue(_write_probe(self.tmp))
        missing_drive = os.path.join(self.tmp, "no-such-dir", "deeper")
        self.assertTrue(_write_probe(missing_drive))
        self.assertFalse(_write_probe(""))


class AtomicWriteSafetyTests(unittest.TestCase):
    """The write must be durable, and a failed fallback must not eat data."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_atomic_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _write(self, path, text):
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)

    def test_atomic_write_flushes_before_replace(self):
        import app.core.safeio as safeio

        target = os.path.join(self.tmp, "book.xlsx")
        calls = {"fsync": 0}
        real_fsync = safeio.os.fsync

        def counting_fsync(fd):
            calls["fsync"] += 1
            return real_fsync(fd)

        safeio.os.fsync = counting_fsync
        try:
            atomic_write(target, lambda tmp: self._write(tmp, "data"))
        finally:
            safeio.os.fsync = real_fsync

        self.assertGreaterEqual(calls["fsync"], 1)
        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "data")

    def test_backups_in_the_same_second_never_overwrite(self):
        path = os.path.join(self.tmp, "book.xlsx")
        self._write(path, "v1")
        first = backup_file(path)
        self._write(path, "v2")
        second = backup_file(path)

        self.assertNotEqual(os.path.abspath(first), os.path.abspath(second))
        self.assertTrue(os.path.isfile(first) and os.path.isfile(second))
        contents = set()
        for name in (first, second):
            with open(name, encoding="utf-8") as fh:
                contents.add(fh.read())
        self.assertEqual(contents, {"v1", "v2"})

    def test_atomic_write_preserves_file_mode(self):
        if os.name == "nt":
            self.skipTest("Windows permissions are ACL based")
        path = os.path.join(self.tmp, "mode.txt")
        self._write(path, "old")
        os.chmod(path, 0o644)

        atomic_write(path, lambda tmp: self._write(tmp, "new"))

        self.assertEqual(stat.S_IMODE(os.stat(path).st_mode), 0o644)

    def test_fallback_restores_original_when_copy_fails(self):
        import app.core.safeio as safeio

        target = os.path.join(self.tmp, "guarded", "out.txt")
        os.makedirs(os.path.dirname(target))
        self._write(target, "original")

        real_copy_over = safeio._copy_over
        state = {"calls": 0}

        def flaky_copy_over(src, dst):
            state["calls"] += 1
            if state["calls"] == 1:
                # Simulate a disk-full / killed process halfway through the
                # in-place overwrite.
                with open(dst, "wb") as fh:
                    fh.write(b"partial")
                raise OSError("磁盘空间不足")
            return real_copy_over(src, dst)

        real_probe = safeio.probe_cache
        safeio.probe_cache = lambda directory: False
        safeio._copy_over = flaky_copy_over
        try:
            with self.assertRaises(OSError):
                safeio.atomic_write(target, lambda tmp: self._write(tmp, "new"))
        finally:
            safeio._copy_over = real_copy_over
            safeio.probe_cache = real_probe

        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "original")

    def test_restore_failure_removes_temp_and_keeps_recovery(self):
        import app.core.safeio as safeio
        from app.core.errors import FillError

        target = os.path.join(self.tmp, "guarded", "out.txt")
        os.makedirs(os.path.dirname(target))
        self._write(target, "original")

        created: list[str] = []
        real_mkstemp = safeio.tempfile.mkstemp

        def recording_mkstemp(prefix="", suffix="", dir=None):
            fd, path = real_mkstemp(prefix=prefix, suffix=suffix, dir=dir)
            created.append(path)
            return fd, path

        def always_fails(src, dst):
            raise OSError("restore failed")

        real_probe = safeio.probe_cache
        real_copy_over = safeio._copy_over
        safeio.probe_cache = lambda directory: False
        safeio._copy_over = always_fails
        safeio.tempfile.mkstemp = recording_mkstemp
        try:
            with self.assertRaises(FillError):
                safeio.atomic_write(target, lambda tmp: self._write(tmp, "new"))
        finally:
            safeio.tempfile.mkstemp = real_mkstemp
            safeio._copy_over = real_copy_over
            safeio.probe_cache = real_probe

        # created[0] is the half-built payload, created[1] the recovery copy.
        self.assertEqual(len(created), 2)
        self.assertFalse(os.path.exists(created[0]), "临时文件未清理")
        self.assertTrue(os.path.isfile(created[1]), "恢复副本应保留给用户")
        os.remove(created[1])

    def test_fallback_removes_a_partial_new_file(self):
        import app.core.safeio as safeio

        target = os.path.join(self.tmp, "guarded", "new.txt")
        os.makedirs(os.path.dirname(target))

        def broken_copy_over(src, dst):
            with open(dst, "wb") as fh:
                fh.write(b"partial")
            raise OSError("磁盘空间不足")

        real_probe = safeio.probe_cache
        real_copy_over = safeio._copy_over
        safeio.probe_cache = lambda directory: False
        safeio._copy_over = broken_copy_over
        try:
            with self.assertRaises(OSError):
                safeio.atomic_write(target, lambda tmp: self._write(tmp, "new"))
        finally:
            safeio._copy_over = real_copy_over
            safeio.probe_cache = real_probe

        self.assertFalse(os.path.exists(target))

    def test_fallback_aborts_before_touching_target_without_recovery(self):
        import app.core.safeio as safeio

        target = os.path.join(self.tmp, "guarded", "out.txt")
        os.makedirs(os.path.dirname(target))
        self._write(target, "original")

        def no_recovery(src, suffix):
            raise OSError("无法创建恢复副本")

        real_make = safeio._make_recovery_copy
        real_probe = safeio.probe_cache
        safeio._make_recovery_copy = no_recovery
        safeio.probe_cache = lambda directory: False
        try:
            with self.assertRaises(OSError):
                safeio.atomic_write(target, lambda tmp: self._write(tmp, "new"))
        finally:
            safeio._make_recovery_copy = real_make
            safeio.probe_cache = real_probe

        with open(target, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "original")


if __name__ == "__main__":
    unittest.main()
