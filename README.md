# Outlook Cleanup

Outlook Cleanup searches your Outlook mailbox through Microsoft Graph, asks a local Ollama model to classify each returned message by subject, and can move selected categories to **Deleted Items** after an explicit confirmation.

## Requirements

- Java 21
- Maven
- An Outlook.com or Hotmail personal Microsoft account
- An app registration in Microsoft Entra ID with public client/device code sign-in enabled and Microsoft Graph delegated `Mail.ReadWrite` permission
- Ollama running locally with a chat model installed (the default is `gemma3:12b`)

## Configure Microsoft sign-in

1. Open the Microsoft Entra admin center and create an app registration.
2. Set **Supported account types** to include personal Microsoft accounts. This app signs in through Microsoft's `consumers` authority.
3. Copy the app's **Application (client) ID**. Do not use the object ID or directory/tenant ID.
4. In the app's authentication settings, enable **Allow public client flows** (device code flow).
5. Add Microsoft Graph **delegated** permission `Mail.ReadWrite`. Grant consent if your account or tenant requires it. The app requests this permission at sign-in.
6. Set `MS_CLIENT_ID` to the Application (client) ID in the environment of the process that launches the app.

For IntelliJ IDEA, add `MS_CLIENT_ID` under **Run → Edit Configurations → Environment variables** for the configuration that runs `Main`. For a terminal, set it in that terminal before starting the app:

```powershell
$env:MS_CLIENT_ID = "your-application-client-id"
```

```bash
export MS_CLIENT_ID="your-application-client-id"
```

The client ID identifies the public app and is not a client secret. Do not put account passwords, access tokens, or refresh tokens in the source tree.

## Configure Ollama

Install and start Ollama, then download the default model:

```bash
ollama pull gemma3:12b
```

The app sends each returned message's **subject** to Ollama at `http://localhost:11434/api/chat`. Keep Ollama running while using the app. To use another model already installed in Ollama, add `-Dollama.model=llama3.1` to the Java run configuration's VM options (in IntelliJ IDEA, under **Run → Edit Configurations → VM options**).

## Build and run

From the repository directory:

```bash
mvn package
```

Then run `Main` from IntelliJ with the environment variable configured above. The project has no executable JAR packaging configured, so `mvn package` builds the classes but does not create a standalone runnable JAR.

On the first run, the app prints Microsoft's device sign-in instructions. Open the shown URL, enter the code, and sign in with the intended Outlook account. Later runs reuse the MSAL cache stored in your user home directory at `~/.outlookcleanup/msal-cache.json` (on Windows, under your user profile). Protect this file as an account credential; remove it to sign in again.

## Search and clean up

At the `Query:` prompt, enter either plain text or supported filters:

- `invoice` — search Outlook for the text `invoice`
- `from:someone@example.com` — match a sender address
- `subject:invoice` — match subjects containing `invoice`
- `received:<2025-01-01` — messages received before that date
- `received:>2025-01-01` — messages received after that date
- `from:someone@example.com subject:invoice` — combine supported filters with AND

The app fetches up to 100 messages per query, displays each result with its Ollama category, and asks which category names to move. Enter one or more exact category names separated by commas (`Promotional`, `Purchase`, `Service Update`, `Personal`, `Work`, `Other`), or press Enter to leave messages in place. Before moving anything, the app shows the count and requires you to type `DELETE`. The messages go to Outlook's **Deleted Items** folder; inspect that folder and use Outlook's recovery/permanent-delete controls as needed.

Press Enter at an empty `Query:` prompt to quit. A query or Ollama error is reported and returns you to the prompt.

## Security notes

- The app requires `Mail.ReadWrite` because moving messages changes the mailbox.
- It stores the MSAL token cache under your user profile, outside this repository.
- Keep local credential caches and build output out of Git. The repository `.gitignore` excludes `tokens/`, `tokens-modify/`, `target/`, and `.env` files.
- Ollama runs locally; message subjects are sent to the local Ollama service for classification.


