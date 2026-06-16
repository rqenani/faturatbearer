# Qenani Fiscal Newsroom V5

Version me:

- Login lokal
- Admin panel për përdorues
- Shtim / modifikim / fshirje userash
- Abonime: trial, monthly, yearly, lifetime
- Status abonimi: active, paused, expired
- Limit ndërmarrjesh për user, p.sh. 3
- Ruajtje Bearer për çdo ndërmarrje/NIPT
- Bearer ruhet i enkriptuar në SQLite
- UI i bardhë si portal/newsroom
- Favicon
- Export CSV / Excel
- Raport artikujsh: 1 faturë me 2 artikuj = 2 rreshta

## Windows

Kliko:

```text
CLICK_ME_START_WINDOWS.bat
```

Hapet:

```text
http://127.0.0.1:5050
```

## Railway

Bëje deploy me GitHub privat dhe shto Volume.

Mount path i rekomanduar:

```text
/appdata
```

Programi përdor automatikisht:

```text
RAILWAY_VOLUME_MOUNT_PATH
```

## Ruajtja e të dhënave

Në lokal krijohet:

```text
data/selfcare_tokens.sqlite3
data/secret.key
data/flask_session.key
```

Në Railway ruhen te Volume, p.sh.:

```text
/appdata/selfcare_tokens.sqlite3
/appdata/secret.key
/appdata/flask_session.key
```

Mos fshi `secret.key`, sepse pa atë nuk deshifrohen Bearer-at.

## Raportet e artikujve

Gjatë export-it:

1. Merr listën nga `/tables`
2. Merr detajin nga `/tableRows`
3. Nëse mungojnë artikujt, lexon PDF-in nga `/tableButtonAction`
4. Nxjerr artikujt nga PDF
5. Në Excel/CSV çdo artikull del rresht më vete

Pra nëse një faturë ka 2 artikuj, do dalë në 2 rreshta.
