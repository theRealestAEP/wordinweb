# Checks the encrypted fixtures with msoffcrypto-tool's decryptor, an
# implementation independent of packages/core: each must decrypt with
# "Password1" to plain.docx, or to plain.doc's streams.
import io, os, struct
import msoffcrypto, olefile

here = os.path.dirname(os.path.abspath(__file__))
path = lambda name: os.path.join(here, name)


def decrypt(name):
    f = msoffcrypto.OfficeFile(open(path(name), "rb"))
    f.load_key(password="Password1")
    out = io.BytesIO()
    if name.endswith(".docx"):
        f.decrypt(out, verify_integrity=True)
    else:
        f.decrypt(out)
    return out.getvalue()


plain_docx = open(path("plain.docx"), "rb").read()
for name in ["agile.docx", "standard.docx"]:
    assert decrypt(name) == plain_docx, name
    print(name, "ok")

plain = olefile.OleFileIO(path("plain.doc"))
for name in ["rc4.doc", "rc4-cryptoapi.doc"]:
    doc = olefile.OleFileIO(io.BytesIO(decrypt(name)))
    word = doc.openstream("WordDocument").read()
    table_name = "1Table" if struct.unpack("<H", word[10:12])[0] & 0x200 else "0Table"
    # msoffcrypto-tool writes lKey as 0; the encrypted file's FIB has the header size.
    encrypted_word = olefile.OleFileIO(path(name)).openstream("WordDocument").read()
    header = struct.unpack("<I", encrypted_word[0x0E:0x12])[0]
    assert doc.openstream(table_name).read()[header:] == plain.openstream(table_name).read(), name
    assert word[0x44:0x5A] == plain.openstream("WordDocument").read()[0x44:0x5A], name
    if plain.exists("Data"):
        assert doc.openstream("Data").read() == plain.openstream("Data").read(), name
    print(name, "ok")
