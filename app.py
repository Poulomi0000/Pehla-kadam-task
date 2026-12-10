
import os
import json
from pathlib import Path
from io import BytesIO

import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from openai import OpenAI
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Pehla Kadam | Support Assistant",
    page_icon="📚",
    layout="wide",
    initial_sidebar_state="collapsed"
)


# ============================================================
# 2. DESIGN AND STYLING
# ============================================================

st.markdown("""
<style>
    /* Main application */
    .stApp {
        background: #f5f7fb;
    }

    .block-container {
        max-width: 1250px;
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }

    /* Header */
    .hero {
        background: linear-gradient(120deg, #17365D, #285b91);
        padding: 28px 32px;
        border-radius: 16px;
        margin-bottom: 22px;
        color: white;
    }

    .hero h1 {
        color: white;
        font-size: 30px;
        font-weight: 750;
        margin: 0;
        padding: 0;
    }

    .hero p {
        color: #e2eaf5;
        font-size: 14px;
        margin-top: 8px;
        margin-bottom: 0;
    }

    /* Section headings */
    h2, h3 {
        color: #17365D;
    }

    /* Cards */
    .info-card {
        background: white;
        border: 1px solid #e5eaf1;
        border-radius: 12px;
        padding: 17px 20px;
        margin-bottom: 12px;
    }

    .info-card p {
        color: #64748b;
        font-size: 13px;
        margin-bottom: 0;
    }

    .info-card h4 {
        color: #17365D;
        margin-top: 0;
        margin-bottom: 6px;
    }

    /* Buttons */
    div.stButton > button,
    div.stDownloadButton > button {
        border-radius: 8px;
        font-weight: 600;
        min-height: 40px;
    }

    div.stButton > button[kind="primary"] {
        background: #17365D;
        border-color: #17365D;
    }

    div.stButton > button[kind="primary"]:hover {
        background: #285b91;
        border-color: #285b91;
    }

    /* Input fields */
    div[data-baseweb="input"] input,
    div[data-baseweb="select"] {
        border-radius: 8px;
    }

    /* Metric cards */
    div[data-testid="stMetric"] {
        background: white;
        border: 1px solid #e5eaf1;
        padding: 14px 17px;
        border-radius: 10px;
    }

    /* Dataframes */
    div[data-testid="stDataFrame"] {
        border: 1px solid #e5eaf1;
        border-radius: 10px;
        overflow: hidden;
    }

    /* Small helper text */
    .helper-text {
        color: #64748b;
        font-size: 13px;
    }

    /* Workflow labels */
    .workflow-number {
        color: #285b91;
        font-weight: 700;
        font-size: 12px;
        letter-spacing: 1px;
    }

    /* Reduce excess vertical gaps */
    div[data-testid="stVerticalBlock"] {
        gap: 0.75rem;
    }

    hr {
        border-color: #e5eaf1;
    }
</style>
""", unsafe_allow_html=True)


# ============================================================
# 3. HEADER
# ============================================================

st.markdown("""
<div class="hero">
    <h1>📚 Pehla Kadam Support Assistant</h1>
    <p>
        Manage customer messages, classify support requests,
        and generate AI-powered replies.
    </p>
</div>
""", unsafe_allow_html=True)


# ============================================================
# 4. ENVIRONMENT AND OPENAI
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

load_dotenv(BASE_DIR / ".env")

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")

OPENAI_MODEL = os.getenv(
    "OPENAI_MODEL",
    "gpt-5.4-mini"
)

if not OPENAI_API_KEY:
    st.error(
        "OpenAI API key not found. "
        "Please add OPENAI_API_KEY to your .env file."
    )
    st.stop()

client = OpenAI(api_key=OPENAI_API_KEY)


# ============================================================
# 5. COMPANY POLICIES
# ============================================================

INTENTS = [
    "payment_failed",
    "refund_request",
    "certificate_not_received",
    "login_issue",
    "course_access",
    "price_question",
    "job_guarantee_question",
    "stop_messages"
]

POLICY = """
You are a customer support assistant for Pehla Kadam,
an online learning company.

Follow these policies strictly.

1. PAYMENT FAILED
If payment failed but money was debited:
- Explain that the amount is automatically reversed
  within 5–7 working days.
- Ask for the UPI transaction ID.
- Never promise an instant refund.

2. REFUND REQUEST
- Full refund within 7 days of purchase if less than
  30% of the course has been watched.
- If 30% or more has been watched, a refund is unavailable.
- Offer a course switch in such cases.

3. CERTIFICATE NOT RECEIVED
- Certificates are issued within 24 hours after passing
  the final test.
- Name corrections take 48 hours.

4. JOB GUARANTEE QUESTIONS
- Never promise a job, placement or internship.
- Explain that courses provide skills, certificates
  and practice.
- Never guarantee employment.

5. PRICE QUESTIONS
- Regular courses cost Rs 249 per course.
- Data Analytics Pro costs Rs 1,499.
- No discount codes.
- No EMI.

6. STOP MESSAGES
- Send only a one-line unsubscribe confirmation.

7. GENERAL RULES
- Every reply must be under 60 words.
- Use Hinglish if the customer writes in Hinglish.
- Otherwise, use the customer's language.
- Be polite and professional.
- Do not use emojis.
- Never invent company policies or promises.
"""


# ============================================================
# 6. SESSION STATE
# ============================================================

defaults = {
    "tagged_df": None,
    "draft_output": None,
    "drafted_ids": [],
    "selected_ids": [],
    "message_picker": [],
    "source_name": None,
    "source_signature": None
}

for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ============================================================
# 7. CSV UPLOAD
# ============================================================

st.markdown("### 1. Your support messages")

with st.container(border=True):

    st.markdown("**Choose your dataset**")

    st.caption(
        "Upload a CSV file or use the default support messages dataset."
    )

    uploaded_file = st.file_uploader(
        "Upload CSV",
        type=["csv"],
        help=(
            "Required columns: message_id and message. "
            "The received_at column is optional."
        )
    )

    if uploaded_file is not None:

        try:
            try:
                df = pd.read_csv(
                    uploaded_file,
                    encoding="utf-8-sig"
                )
            except UnicodeDecodeError:
                uploaded_file.seek(0)
                df = pd.read_csv(
                    uploaded_file,
                    encoding="latin1"
                )

            current_source_name = uploaded_file.name
            source_signature = (
                uploaded_file.name,
                uploaded_file.size
            )

            st.success(
                f"Uploaded: {uploaded_file.name}"
            )

        except Exception as e:
            st.error(f"Could not read the uploaded CSV: {e}")
            st.stop()

    else:

        default_path = BASE_DIR / "support_messages_200.csv"

        if not default_path.exists():
            st.warning(
                "Upload a CSV file to begin. "
                "The default support_messages_200.csv was not found."
            )
            st.stop()

        try:
            df = pd.read_csv(default_path)

            current_source_name = "support_messages_200.csv"
            source_signature = (
                "support_messages_200.csv",
                default_path.stat().st_size
            )

            st.info(
                "Using the default support_messages_200.csv file."
            )

        except Exception as e:
            st.error(f"Could not read the default CSV: {e}")
            st.stop()


# ============================================================
# 8. VALIDATE DATASET
# ============================================================

required_columns = ["message_id", "message"]

missing_columns = [
    col for col in required_columns
    if col not in df.columns
]

if missing_columns:
    st.error(
        "Missing required columns: "
        + ", ".join(missing_columns)
    )
    st.info(
        "Your CSV must contain message_id and message columns."
    )
    st.stop()

if df.empty:
    st.error("The CSV file is empty.")
    st.stop()

if df["message_id"].isna().any():
    st.error("Some message IDs are empty.")
    st.stop()

if df["message"].isna().any():
    st.error("Some messages are empty.")
    st.stop()

df["message_id"] = df["message_id"].astype(str).str.strip()
df["message"] = df["message"].astype(str)

if (df["message_id"] == "").any():
    st.error("Some message IDs are blank.")
    st.stop()

if (df["message"].str.strip() == "").any():
    st.error("Some messages are blank.")
    st.stop()

if df["message_id"].duplicated().any():
    st.error("Message IDs must be unique.")
    st.stop()


# Reset results when the source file changes.
if st.session_state.source_signature != source_signature:

    st.session_state.tagged_df = None
    st.session_state.draft_output = None
    st.session_state.drafted_ids = []
    st.session_state.selected_ids = []
    st.session_state.message_picker = []
    st.session_state.source_name = current_source_name
    st.session_state.source_signature = source_signature


# Dataset summary
col1, col2, col3 = st.columns(3)

with col1:
    st.metric("Total messages", len(df))

with col2:
    st.metric("CSV columns", len(df.columns))

with col3:
    st.metric(
        "Dataset",
        "Uploaded" if uploaded_file is not None else "Default"
    )

with st.expander("Preview dataset"):
    st.dataframe(
        df.head(10),
        use_container_width=True,
        hide_index=True
    )

st.divider()


# ============================================================
# 9. CLASSIFICATION FUNCTION
# ============================================================

def classify_messages(dataframe):

    results = []

    batch_size = 20

    total_batches = (
        len(dataframe) + batch_size - 1
    ) // batch_size

    progress = st.progress(0)
    status = st.empty()

    for batch_number, start in enumerate(
        range(0, len(dataframe), batch_size),
        start=1
    ):

        batch = dataframe.iloc[
            start:start + batch_size
        ]

        messages = [
            {
                "message_id": row["message_id"],
                "message": row["message"]
            }
            for _, row in batch.iterrows()
        ]

        prompt = f"""
Classify each customer message for Pehla Kadam.

Choose exactly one of these intents:

{json.dumps(INTENTS)}

Rules:
- Every message must receive exactly one intent.
- Do not create new categories.
- Return every message_id exactly once.
- Do not add explanations.

Messages:

{json.dumps(messages, ensure_ascii=False)}
"""

        schema = {
            "type": "object",
            "properties": {
                "results": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "message_id": {
                                "type": "string"
                            },
                            "intent": {
                                "type": "string",
                                "enum": INTENTS
                            }
                        },
                        "required": [
                            "message_id",
                            "intent"
                        ],
                        "additionalProperties": False
                    }
                }
            },
            "required": ["results"],
            "additionalProperties": False
        }

        try:

            response = client.responses.create(
                model=OPENAI_MODEL,
                input=prompt,
                text={
                    "format": {
                        "type": "json_schema",
                        "name": "message_classification",
                        "strict": True,
                        "schema": schema
                    }
                }
            )

            response_data = json.loads(
                response.output_text
            )

            batch_results = response_data["results"]

            expected_ids = set(
                batch["message_id"].tolist()
            )

            returned_ids = [
                item["message_id"]
                for item in batch_results
            ]

            if (
                len(returned_ids) != len(expected_ids)
                or set(returned_ids) != expected_ids
            ):
                raise ValueError(
                    "Classification did not return exactly "
                    "one result per message."
                )

            results.extend(batch_results)

        except Exception as e:
            progress.empty()
            status.empty()
            raise RuntimeError(
                f"Classification failed: {e}"
            )

        progress.progress(
            batch_number / total_batches
        )

        status.caption(
            f"Classifying batch {batch_number} of {total_batches}..."
        )

    progress.empty()
    status.empty()

    intent_df = pd.DataFrame(results)

    final_df = dataframe.merge(
        intent_df,
        on="message_id",
        how="left",
        validate="one_to_one"
    )

    if final_df["intent"].isna().any():
        raise ValueError("Some messages were not classified.")

    return final_df


# ============================================================
# 10. DRAFT GENERATION FUNCTION
# ============================================================

def generate_drafts(selected_dataframe):

    messages = [
        {
            "message_id": row["message_id"],
            "message": row["message"],
            "intent": row["intent"]
        }
        for _, row in selected_dataframe.iterrows()
    ]

    prompt = f"""
Write customer support replies for Pehla Kadam.

Follow these company policies:

{POLICY}

Return one reply for each message_id.

Customer messages:

{json.dumps(messages, ensure_ascii=False)}
"""

    schema = {
        "type": "object",
        "properties": {
            "replies": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "message_id": {
                            "type": "string"
                        },
                        "draft_reply": {
                            "type": "string"
                        }
                    },
                    "required": [
                        "message_id",
                        "draft_reply"
                    ],
                    "additionalProperties": False
                }
            }
        },
        "required": ["replies"],
        "additionalProperties": False
    }

    response = client.responses.create(
        model=OPENAI_MODEL,
        input=prompt,
        text={
            "format": {
                "type": "json_schema",
                "name": "support_replies",
                "strict": True,
                "schema": schema
            }
        }
    )

    response_data = json.loads(
        response.output_text
    )

    replies = response_data["replies"]

    expected_ids = set(
        selected_dataframe["message_id"].tolist()
    )

    returned_ids = [
        item["message_id"]
        for item in replies
    ]

    if (
        len(returned_ids) != len(expected_ids)
        or set(returned_ids) != expected_ids
    ):
        raise ValueError(
            "The AI did not return exactly one reply "
            "for every selected message."
        )

    for item in replies:

        item["draft_reply"] = item["draft_reply"].strip()

        if len(item["draft_reply"].split()) >= 60:
            raise ValueError(
                f"Reply for message {item['message_id']} "
                "contains 60 or more words. "
                "Please generate again."
            )

    replies_df = pd.DataFrame(replies)

    final_output = selected_dataframe.merge(
        replies_df,
        on="message_id",
        how="left",
        validate="one_to_one"
    )

    if final_output["draft_reply"].isna().any():
        raise ValueError("Some replies are missing.")

    return final_output


# ============================================================
# 11. EXCEL EXPORT FUNCTION
# ============================================================

def create_excel(dataframe):

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        dataframe.to_excel(
            writer,
            index=False,
            sheet_name="Support Messages"
        )

        worksheet = writer.sheets["Support Messages"]

        header_fill = PatternFill(
            start_color="17365D",
            end_color="17365D",
            fill_type="solid"
        )

        header_font = Font(
            color="FFFFFF",
            bold=True
        )

        for cell in worksheet[1]:

            cell.fill = header_fill
            cell.font = header_font

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for column_number, column_cells in enumerate(
            worksheet.columns,
            start=1
        ):

            column_letter = get_column_letter(
                column_number
            )

            max_length = 0

            for cell in column_cells:

                if cell.value is not None:
                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )

            worksheet.column_dimensions[
                column_letter
            ].width = min(
                max(max_length + 3, 15),
                55
            )

    output.seek(0)

    return output.getvalue()


# ============================================================
# 12. WORKFLOW NAVIGATION
# ============================================================

st.markdown("### 2. Choose what you want to do")

workflow = st.radio(
    "Select a workflow",
    [
        "Tag all messages",
        "Generate replies for 10 messages"
    ],
    horizontal=True,
    key="workflow_choice"
)


# ============================================================
# 13. WORKFLOW ONE: CLASSIFY ALL
# ============================================================

if workflow == "Tag all messages":

    st.markdown("### Classify your support messages")

    st.markdown("""
    <div class="info-card">
        <h4>Intent classification</h4>
        <p>
            Automatically categorize every customer message into
            one of eight predefined support categories.
            This workflow does not generate customer replies.
        </p>
    </div>
    """, unsafe_allow_html=True)

    if st.button(
        "Classify all messages",
        type="primary",
        use_container_width=True,
        key="classify_all"
    ):

        try:

            with st.spinner("Classifying messages..."):

                st.session_state.tagged_df = classify_messages(df)

                st.session_state.draft_output = None
                st.session_state.drafted_ids = []

            st.success("All messages classified successfully.")

        except Exception as e:
            st.error(str(e))

    if st.session_state.tagged_df is not None:

        tagged_df = st.session_state.tagged_df

        st.divider()

        st.markdown("### Classification results")

        col1, col2, col3 = st.columns(3)

        with col1:
            st.metric(
                "Messages classified",
                len(tagged_df)
            )

        with col2:
            st.metric(
                "Unique intents",
                tagged_df["intent"].nunique()
            )

        with col3:
            st.metric(
                "Unclassified messages",
                int(tagged_df["intent"].isna().sum())
            )

        st.dataframe(
            tagged_df,
            use_container_width=True,
            hide_index=True
        )

        st.markdown("### Intent distribution")

        intent_counts = (
            tagged_df["intent"]
            .value_counts()
            .rename_axis("Intent")
            .reset_index(name="Messages")
        )

        st.bar_chart(
            intent_counts.set_index("Intent")
        )

        st.divider()

        st.markdown("### Download results")

        col1, col2 = st.columns(2)

        with col1:

            st.download_button(
                "Download Excel",
                data=create_excel(tagged_df),
                file_name="pehla_kadam_tagged_messages.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

        with col2:

            st.download_button(
                "Download CSV",
                data=tagged_df.to_csv(
                    index=False
                ).encode("utf-8-sig"),
                file_name="pehla_kadam_tagged_messages.csv",
                mime="text/csv",
                use_container_width=True
            )


# ============================================================
# 14. WORKFLOW TWO: SELECT 10 AND GENERATE REPLIES
# ============================================================

elif workflow == "Generate replies for 10 messages":

    st.markdown("### Generate customer support replies")

    st.markdown("""
    <div class="info-card">
        <h4>Select 10 messages</h4>
        <p>
            Search for customer messages, choose exactly 10,
            and generate replies that follow Pehla Kadam's policies.
        </p>
    </div>
    """, unsafe_allow_html=True)

    # --------------------------------------------------------
    # CLASSIFY FIRST IF REQUIRED
    # --------------------------------------------------------

    if st.session_state.tagged_df is None:

        st.warning(
            "The messages need to be classified before "
            "you can generate replies."
        )

        if st.button(
            "Classify messages and continue",
            type="primary",
            use_container_width=True
        ):

            try:

                with st.spinner("Classifying messages..."):

                    st.session_state.tagged_df = classify_messages(df)

                st.success("Classification completed.")
                st.rerun()

            except Exception as e:
                st.error(str(e))

        st.stop()

    tagged_df = st.session_state.tagged_df.copy()

    # --------------------------------------------------------
    # SEARCH
    # --------------------------------------------------------

    st.markdown("#### Find messages")

    search_text = st.text_input(
        "Search by message content or ID",
        placeholder="Example: payment failed, refund, MSG001...",
        label_visibility="collapsed"
    )

    if search_text.strip():

        filtered_df = tagged_df[
            tagged_df["message"].str.contains(
                search_text,
                case=False,
                na=False
            )
            |
            tagged_df["message_id"].str.contains(
                search_text,
                case=False,
                na=False
            )
        ]

    else:
        filtered_df = tagged_df

    st.caption(
        f"{len(filtered_df)} matching messages out of {len(tagged_df)}."
    )

    # --------------------------------------------------------
    # COMPACT MESSAGE PICKER
    # --------------------------------------------------------

    st.markdown("#### Choose your 10 messages")

    st.caption(
        "Click the box below and search/select messages. "
        "You can select up to 10."
    )

    current_selection = st.session_state.message_picker

    # Keep selected messages available even if they do not
    # match the current search.
    visible_ids = filtered_df["message_id"].tolist()

    picker_options = list(dict.fromkeys(
        visible_ids + current_selection
    ))

    message_lookup = (
        tagged_df.set_index("message_id")["message"].to_dict()
    )

    def format_message_option(message_id):

        message = message_lookup.get(
            message_id,
            ""
        )

        preview = " ".join(str(message).split())

        if len(preview) > 75:
            preview = preview[:75] + "..."

        return f"{message_id}  |  {preview}"

    # Clear button must appear before the multiselect widget.
    clear_col, count_col = st.columns([1, 3])

    with clear_col:

        if st.button(
            "Clear selection",
            use_container_width=True
        ):

            st.session_state.message_picker = []
            st.session_state.selected_ids = []
            st.session_state.draft_output = None
            st.session_state.drafted_ids = []

            st.rerun()

    with count_col:

        st.caption(
            "Select messages from the searchable dropdown."
        )

    selected_ids = st.multiselect(
        "Selected messages",
        options=picker_options,
        format_func=format_message_option,
        max_selections=10,
        key="message_picker",
        placeholder="Search and select customer messages...",
        help=(
            "You can search within this dropdown and select "
            "up to 10 messages."
        )
    )

    st.session_state.selected_ids = selected_ids

    selected_count = len(selected_ids)

    # Clear old drafts if the selection has changed.
    if (
        st.session_state.draft_output is not None
        and set(selected_ids) != set(st.session_state.drafted_ids)
    ):

        st.session_state.draft_output = None
        st.session_state.drafted_ids = []

    # --------------------------------------------------------
    # SELECTION STATUS
    # --------------------------------------------------------

    st.divider()

    status_col, remaining_col = st.columns(2)

    with status_col:

        st.metric(
            "Messages selected",
            f"{selected_count} / 10"
        )

    with remaining_col:

        st.metric(
            "Messages remaining",
            max(0, 10 - selected_count)
        )

    st.progress(
        min(selected_count / 10, 1.0)
    )

    # --------------------------------------------------------
    # COMPACT SELECTED MESSAGE PREVIEW
    # --------------------------------------------------------

    if selected_count > 0:

        st.markdown("#### Your selected messages")

        selected_preview = tagged_df[
            tagged_df["message_id"].isin(selected_ids)
        ].copy()

        selected_preview["message_preview"] = (
            selected_preview["message"]
            .apply(
                lambda x: (
                    x[:100] + "..."
                    if len(x) > 100
                    else x
                )
            )
        )

        st.dataframe(
            selected_preview[
                ["message_id", "intent", "message_preview"]
            ],
            use_container_width=True,
            hide_index=True,
            height=min(250, 45 + 38 * selected_count),
            column_config={
                "message_id": st.column_config.TextColumn(
                    "Message ID",
                    width="small"
                ),
                "intent": st.column_config.TextColumn(
                    "Intent",
                    width="medium"
                ),
                "message_preview": st.column_config.TextColumn(
                    "Customer message",
                    width="large"
                )
            }
        )

    else:

        st.info(
            "No messages selected yet. Search above to get started."
        )

    # --------------------------------------------------------
    # GENERATE BUTTON
    # --------------------------------------------------------

    if selected_count == 10:

        st.success(
            "You have selected exactly 10 messages. "
            "You are ready to generate replies."
        )

    elif selected_count < 10:

        st.info(
            f"Select {10 - selected_count} more message(s) "
            "to enable reply generation."
        )

    if st.button(
        "Generate 10 draft replies",
        type="primary",
        use_container_width=True,
        disabled=(selected_count != 10),
        key="generate_drafts"
    ):

        try:

            selected_df = tagged_df[
                tagged_df["message_id"].isin(selected_ids)
            ].copy()

            # Preserve original dataset order.
            selected_df = selected_df[
                selected_df["message_id"].map(
                    lambda x: x in selected_ids
                )
            ]

            with st.spinner(
                "Generating your 10 policy-based replies..."
            ):

                draft_output = generate_drafts(selected_df)

                output_columns = (
                    list(df.columns)
                    + ["intent", "draft_reply"]
                )

                draft_output = draft_output[
                    output_columns
                ]

                st.session_state.draft_output = draft_output
                st.session_state.drafted_ids = list(selected_ids)

            st.success("Your 10 draft replies are ready!")

        except Exception as e:
            st.error(str(e))

    # --------------------------------------------------------
    # RESULTS
    # --------------------------------------------------------

    if st.session_state.draft_output is not None:

        draft_output = st.session_state.draft_output

        st.divider()

        st.markdown("### Generated replies")

        st.caption(
            "Only your 10 selected messages are included below."
        )

        st.metric(
            "Draft replies generated",
            len(draft_output)
        )

        st.dataframe(
            draft_output,
            use_container_width=True,
            hide_index=True,
            height=420
        )

        # ----------------------------------------------------
        # DOWNLOAD ONLY 10 SELECTED ROWS
        # ----------------------------------------------------

        st.markdown("### Download your replies")

        col1, col2 = st.columns(2)

        with col1:

            st.download_button(
                "Download Excel",
                data=create_excel(draft_output),
                file_name="pehla_kadam_10_draft_replies.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

        with col2:

            st.download_button(
                "Download CSV",
                data=draft_output.to_csv(
                    index=False
                ).encode("utf-8-sig"),
                file_name="pehla_kadam_10_draft_replies.csv",
                mime="text/csv",
                use_container_width=True
            )


# ============================================================
# 15. FOOTER
# ============================================================

st.divider()

st.markdown("""
<div style="text-align:center; padding: 10px 0 0 0;">
    <p style="color:#17365D; font-weight:700; margin-bottom:3px;">
        Pehla Kadam Support Assistant
    </p>
    <p style="color:#94a3b8; font-size:12px;">
        AI-powered customer support management
        · Please review generated replies before sending.
    </p>
</div>
""", unsafe_allow_html=True)
