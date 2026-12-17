import base64

from nacl.signing import SigningKey

from office_organizer.updater import is_newer, parse_version, verify_signature


def test_versions():
    assert parse_version("v1.2.3") == (1, 2, 3)
    assert is_newer("0.10.0", "0.9.9")
    assert not is_newer("0.2.0", "0.2.0")
    assert not is_newer("garbage", "0.2.0")


def test_signature():
    key = SigningKey.generate()
    pub = base64.b64encode(bytes(key.verify_key)).decode()
    data = b"exe bytes"
    sig = base64.b64encode(key.sign(data).signature).decode()
    assert verify_signature(data, sig, pub)
    assert not verify_signature(data + b"x", sig, pub)
    assert not verify_signature(data, "not base64!!", pub)
    other = base64.b64encode(bytes(SigningKey.generate().verify_key)).decode()
    assert not verify_signature(data, sig, other)


def _fake_download(monkeypatch, payload: bytes):
    import io

    from office_organizer import updater

    class Resp(io.BytesIO):
        headers = {"Content-Length": str(len(payload))}

        def __enter__(self):
            return self

        def __exit__(self, *a):
            return False

    monkeypatch.setattr(updater.urllib.request, "urlopen", lambda *a, **k: Resp(payload))


def test_download_and_swap(tmp_path, monkeypatch):
    from office_organizer import updater

    key = SigningKey.generate()
    monkeypatch.setattr(updater, "PUBLIC_KEY", base64.b64encode(bytes(key.verify_key)).decode())
    exe = tmp_path / "OfficeOrganizer.exe"
    exe.write_bytes(b"old")
    new = b"new exe"
    _fake_download(monkeypatch, new)
    latest = {"url": updater.DOWNLOAD_PREFIX + "v9/OfficeOrganizer.exe",
              "signature": base64.b64encode(key.sign(new).signature).decode()}
    updater.Updater._download_and_swap(latest, exe)
    assert exe.read_bytes() == new
    assert (tmp_path / "OfficeOrganizer.exe.old").read_bytes() == b"old"
    assert not (tmp_path / "OfficeOrganizer.exe.new").exists()


def test_bad_signature_leaves_exe_alone(tmp_path, monkeypatch):
    import pytest

    from office_organizer import updater

    key = SigningKey.generate()
    monkeypatch.setattr(updater, "PUBLIC_KEY", base64.b64encode(bytes(key.verify_key)).decode())
    exe = tmp_path / "OfficeOrganizer.exe"
    exe.write_bytes(b"old")
    _fake_download(monkeypatch, b"tampered")
    latest = {"url": updater.DOWNLOAD_PREFIX + "v9/OfficeOrganizer.exe",
              "signature": base64.b64encode(key.sign(b"the real exe").signature).decode()}
    with pytest.raises(ValueError):
        updater.Updater._download_and_swap(latest, exe)
    assert exe.read_bytes() == b"old"
    assert not (tmp_path / "OfficeOrganizer.exe.new").exists()


def test_rejects_foreign_url(tmp_path):
    import pytest

    from office_organizer import updater

    with pytest.raises(ValueError):
        updater.Updater._download_and_swap({"url": "https://evil.example/x.exe", "signature": ""}, tmp_path / "a.exe")
