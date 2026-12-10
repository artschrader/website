# ArtSchrader.com

A responsive personal website built with Angular. The supplied logo and pencil sketch are served from `public/images`.

## Run locally

```bash
npm install
npm start
```

Open [http://localhost:4200](http://localhost:4200).

## Run with Docker Compose

Build and start the production container:

```bash
docker compose up --build -d
```

Open [http://localhost:8080](http://localhost:8080). Compose mounts `public/auth-config.json` into the container, so update its client ID without rebuilding the image. Stop the container with:

```bash
docker compose down
```

## Enable Microsoft sign-in

1. Register a single-page application in the [Microsoft Entra admin center](https://entra.microsoft.com/).
2. Set supported account types to **Personal Microsoft accounts only**.
3. Under **Authentication**, add the SPA redirect URI for the address you use: `http://localhost:4200` for `npm start`, or `http://localhost:8080` for Docker Compose. Add the production site origin as a redirect URI when deploying.
4. Put the app's **Application (client) ID** in `public/auth-config.json`:

   ```json
   {
     "clientId": "YOUR_APPLICATION_CLIENT_ID",
     "authority": "https://login.microsoftonline.com/consumers"
   }
   ```

The client ID is public configuration for a browser application; do not add a client secret to this project. The app uses the MSAL popup flow and requests only OpenID Connect sign-in scopes (`openid`, `profile`, and `email`). Allow popups for the site if your browser blocks them.

This version signs users in and shows their account name only. It has no backend, owner dashboard, protected data, or privileged operations; browser sign-in alone must not be used to protect server-side resources.

## Build

```bash
npm run build
```
