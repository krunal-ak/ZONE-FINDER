# ZONE-FINDER

Simple zone lookup website for Deep International Courier with admin upload support.

## Run locally

1. Install dependencies:

```bash
npm install
```

2. Start the server:

```bash
npm start
```

3. Open the app:

http://localhost:3000

## Admin features

- Login with admin password
- Upload Excel files for Australia, New Zealand, USA, Canada
- Save files to the server `/data` folder
- Change or remove the admin password

## Notes

- Uploaded files are stored in the `data/` folder.
- Admin credentials are saved in a local SQLite database file.
- This site must run on a Node server to use upload/storage features.
