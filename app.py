"""Streamlit deployment UI for Outlook Mail RAG Reply Assistant."""

from __future__ import annotations

import os

import requests
import streamlit as st
from dotenv import load_dotenv
from openai import OpenAIError

from rag_mail import (
    complete_device_login,
    create_msal_client,
    group_conversations,
    search_mail,
    start_device_login,
    build_reply_brief,
)


load_dotenv()
st.set_page_config(page_title="Outlook Mail RAG", page_icon="📨", layout="wide")
st.title("Outlook Mail RAG Reply Assistant")
st.caption(
    "Search Outlook, review messages in received-time order, and prepare a "
    "source-grounded summary for your reply."
)

with st.sidebar:
    st.subheader("Configuration")
    client_id = os.getenv("AZURE_CLIENT_ID", "").strip()
    tenant_id = os.getenv("AZURE_TENANT_ID", "common").strip() or "common"
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    model = os.getenv("OPENAI_MODEL", "gpt-4o-mini").strip()
    st.caption("Use a Microsoft Entra public-client app with delegated Mail.Read permission.")
    if not client_id:
        st.warning("Set AZURE_CLIENT_ID in your .env file to enable mailbox sign-in.")

    st.divider()
    st.subheader("Email privacy")
    consent = st.checkbox(
        "I understand the selected thread will be sent to OpenAI for embeddings "
        "and summarization.",
        value=False,
        disabled=not bool(api_key),
    )
    if not api_key:
        st.info("Set OPENAI_API_KEY to enable RAG retrieval and LLM summaries.")

if "msal_client" not in st.session_state and client_id:
    try:
        st.session_state.msal_client = create_msal_client(client_id, tenant_id)
    except (ValueError, RuntimeError) as error:
        st.error(str(error))

if "graph_token" not in st.session_state:
    st.session_state.graph_token = None

if st.session_state.get("msal_client") and not st.session_state.graph_token:
    if st.button("Sign in to Microsoft Outlook", type="primary"):
        try:
            st.session_state.device_flow = start_device_login(st.session_state.msal_client)
        except (RuntimeError, ValueError) as error:
            st.error(str(error))

    flow = st.session_state.get("device_flow")
    if flow:
        st.info(flow.get("message", "Complete sign-in in your browser using the displayed code."))
        if st.button("I completed sign-in"):
            with st.spinner("Waiting for Microsoft sign-in..."):
                try:
                    st.session_state.graph_token = complete_device_login(
                        st.session_state.msal_client, flow
                    )
                    st.session_state.pop("device_flow", None)
                    st.rerun()
                except (RuntimeError, ValueError) as error:
                    st.error(str(error))

if st.session_state.graph_token:
    with st.form("mail-search"):
        keyword = st.text_input("Search Outlook by keyword or phrase")
        max_results = st.slider("Maximum matching messages", min_value=10, max_value=200, value=100, step=10)
        submitted = st.form_submit_button("Search mailbox", type="primary")

    if submitted:
        st.session_state.messages = []
        st.session_state.brief = None
        try:
            with st.spinner("Searching Microsoft Graph..."):
                st.session_state.messages = search_mail(
                    st.session_state.graph_token, keyword, max_results
                )
                st.session_state.search_keyword = keyword.strip()
                st.session_state.brief = None
        except (RuntimeError, ValueError) as error:
            st.error(str(error))
        except requests.RequestException as error:
            st.error(f"Could not connect to Microsoft Graph: {error}")

    messages = st.session_state.get("messages", [])
    if messages:
        conversations = group_conversations(messages)
        labels = {}
        for conversation_id, thread in conversations.items():
            first = thread[0]
            last = thread[-1]
            subject = first.get("subject") or "(No subject)"
            last_date = last.get("receivedDateTime", "Unknown date")
            labels[conversation_id] = (
                f"{subject} — {len(thread)} message(s), latest {last_date}"
            )

        st.success(
            f"Found {len(messages)} matching message(s) across "
            f"{len(conversations)} conversation(s). Messages are ordered oldest first."
        )
        selected_id = st.selectbox(
            "Choose a conversation to review",
            options=list(conversations),
            format_func=lambda conversation_id: labels[conversation_id],
        )
        selected_thread = conversations[selected_id]

        with st.expander("Chronological email chain", expanded=True):
            for index, message in enumerate(selected_thread, start=1):
                sender = (
                    (message.get("from") or {})
                    .get("emailAddress", {})
                    .get("name", "Unknown sender")
                )
                received = message.get("receivedDateTime", "Unknown date")
                st.markdown(
                    f"**Mail {index} · {received} · {sender}**  \n"
                    f"**Subject:** {message.get('subject') or '(No subject)'}"
                )
                body = message.get("body") or {}
                content = body.get("content") or message.get("bodyPreview") or "(No body)"
                if (body.get("contentType") or "").lower() == "html":
                    from bs4 import BeautifulSoup

                    content = BeautifulSoup(content, "html.parser").get_text(" ", strip=True)
                st.write(content)
                st.divider()

        if not api_key:
            st.warning("Add OPENAI_API_KEY in .env to enable the RAG summary.")
        elif not consent:
            st.warning("Confirm the email privacy notice in the sidebar before summarizing.")
        elif st.button("Generate reply brief", type="primary"):
            try:
                with st.spinner("Indexing thread, retrieving context, and summarizing..."):
                    st.session_state.brief = build_reply_brief(
                        selected_thread,
                        st.session_state.get("search_keyword", ""),
                        api_key,
                        model,
                    )
                    st.session_state.brief_conversation_id = selected_id
            except (RuntimeError, ValueError, OpenAIError) as error:
                st.error(f"Could not create the reply brief: {error}")

        brief_data = st.session_state.get("brief")
        if brief_data and st.session_state.get("brief_conversation_id") == selected_id:
            st.subheader("Reply brief")
            st.markdown(brief_data["brief"])
            st.caption(
                f"Grounded in {brief_data['message_count']} thread message(s); "
                f"{brief_data['retrieved_count']} semantically retrieved source(s)."
            )
            with st.expander("Retrieved source messages"):
                for source in brief_data["sources"]:
                    st.write(
                        f"[Mail {source['mail_index']}] {source['received']} · "
                        f"{source['sender']} · {source['subject']}"
                    )
    elif "messages" in st.session_state:
        st.info("No messages matched that search. Try another keyword.")

elif not client_id:
    st.info("Configure the Microsoft Entra app settings in .env, then restart the app.")

st.divider()
st.caption(
    "Search uses Microsoft Graph delegated Mail.Read. Email bodies are sent to the "
    "configured OpenAI API only after explicit consent. This app does not send replies."
)
