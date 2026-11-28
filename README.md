# Outlook Mail RAG Reply Assistant

Search an authenticated Outlook mailbox by keyword, group matching emails into conversation threads, append each thread in received-time order, and generate a concise, source-grounded reply brief using retrieval-augmented generation (RAG).

## Deliverables

- `project.ipynb` — guided notebook with opt-in Graph and RAG workflow.
- `app.py` — Streamlit deployment interface.
- `report.pdf` — project report.
- `requirements.txt` — Python dependencies.
- `README.md` — setup and run instructions.

## Architecture

1. **Authentication:** MSAL device-code flow with Microsoft Graph delegated `Mail.Read` access. No client secret is needed or stored.
2. **Search:** Microsoft Graph message search (`$search`); results are paginated up to the configured cap.
3. **Thread assembly:** matching messages are grouped by `conversationId` and sorted oldest-first by `receivedDateTime`.
4. **RAG:** LangChain converts messages to source-attributed documents, OpenAI embeddings index them in a per-request FAISS vector store, and semantic retrieval finds relevant emails.
5. **Thread summary:** a LangChain `ChatOpenAI` chain summarizes every message in bounded chronological batches, then synthesizes a concise reply brief with source/date citations, latest status, open questions, and reply guidance.

The app does not automatically send a response. It produces a brief for the user to review before replying.

## Requirements and setup

- Python 3.10 or later.
- A Microsoft Entra app registration configured as a public client.
- Delegated Microsoft Graph `Mail.Read` permission and any required tenant consent.
- An OpenAI API key for embeddings and LLM summaries.

```powershell
cd Final_Capstone_Project
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
Copy-Item .env.example .env
```

Edit `.env` with the Entra application client ID, tenant ID, and OpenAI API key. Never commit `.env` or paste secrets into the notebook.

In Entra, add the app's public-client/device-code configuration, grant delegated `Mail.Read`, and complete administrator/user consent if your organization requires it. This app uses device-code flow and does not require a redirect URI or client secret.

## Run the Streamlit app

```powershell
streamlit run app.py
```

Select **Sign in to Microsoft Outlook**, follow the device-code instructions, search a keyword, select a conversation, review its chronological messages, accept the email-processing notice, then choose **Generate reply brief**.

## Run the notebook

Open `project.ipynb` from this folder in Jupyter or VS Code, select the project's Python environment, and run cells in order. The notebook does not search a mailbox by default. Set `RUN_LIVE_DEMO = True` in the final cell only when you are ready to authenticate and send selected email content to OpenAI for embedding and summarization.

## Privacy and limitations

- Microsoft Graph reads mailbox messages only after the user signs in and grants delegated consent.
- Email content is sent to OpenAI for vector embeddings and generated summaries only after the explicit consent checkbox in the app (or the user opts in to the notebook's live demo). Review your organization's policies and the provider's data terms first.
- Tokens are held in Streamlit session state; no mailbox data or token is written to a project database.
- Retrieval and summarization run per selected conversation; message bodies are clipped to 4,000 characters for indexing/context. Attachments are not downloaded or analyzed.
- Search results are capped at 200 matching messages. Graph search matching/ranking and tenant policies can affect results.
- Validate the summary and citations against the original thread before replying; the LLM can make mistakes.

## Generate the report and ZIP

From the parent workspace folder, run:

```powershell
python .\Final_Capstone_Project\build_report.py
Compress-Archive -Path .\Final_Capstone_Project\* -DestinationPath .\Final_Capstone_Project.zip -Force
```
