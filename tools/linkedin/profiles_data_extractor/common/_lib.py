"""
Shared search/formatting/color helpers for the LinkedIn profiles data extractor.

All Streamlit pages inside this package (``dataentry``, ``reachout``,
``history``, ``dashboard``) import from here so the fuzzy-search algorithm,
Excel formatting glue, and color-gradient generator each live in exactly one
place instead of being copy-pasted per page.
"""

import difflib
import logging
import re
from pathlib import Path

import pandas as pd
import streamlit as st
from excel_format_manager import apply_excel_formatting
from history_manager import log_history

log = logging.getLogger(__name__)

DEFAULT_SEARCH_COLUMNS = ('name', 'job_title', 'location')
DATE_COLUMNS = ('date_contacted', 'date_connected', 'date_revocation', 'date_discarded')


def _best_word_score(search_word, profile_words):
    """Best match score (0-100) of one search word against a profile's words."""
    best_score = 0

    for profile_word in profile_words:
        profile_word_lower = profile_word.lower()

        # Strategy 1: Exact match (highest priority)
        # "ana" exactly matches "ana" → 100 points
        if search_word == profile_word_lower:
            best_score = 100
            break

        # Strategy 2: Partial substring match
        # "izq" is substring of "izquierdo" → 80 points scaled by length ratio
        elif search_word in profile_word_lower:
            score = 80 * (len(search_word) / len(profile_word_lower))
            if score > best_score:
                best_score = score

        # Strategy 3: Fuzzy matching for typos/similar words
        else:
            # Use difflib for sequence similarity (handles typos like "izq" ≈ "izqu")
            ratio = difflib.SequenceMatcher(None, search_word, profile_word_lower).ratio()
            if ratio > 0.8:  # Only high similarity matches
                score = 60 * ratio
                if score > best_score:
                    best_score = score

            # Strategy 4: Prefix matching for abbreviations
            # "ana" matches start of "ana maría" → 70 points scaled by coverage
            if len(search_word) >= 2 and len(profile_word_lower) > len(search_word):
                if profile_word_lower.startswith(search_word):
                    score = 70 * (len(search_word) / len(profile_word_lower))
                    if score > best_score:
                        best_score = score
    return best_score


def fuzzy_search_profiles(df, search_query, columns=DEFAULT_SEARCH_COLUMNS, max_results=100):
    """
    Perform intelligent fuzzy search across one or more profile fields with
    multi-word support and relevance ranking.

    This function implements a sophisticated search algorithm that:
    - Splits search queries into multiple words
    - Matches each word against the combined text of ``columns`` using
      multiple strategies
    - Ranks results by relevance score based on match quality and coverage
    - Supports partial matches, fuzzy matching, and prefix matching
    - Combines scores from all matching fields for comprehensive results

    Args:
        df (pandas.DataFrame): DataFrame containing profile data to search
        search_query (str): Search string that can contain multiple words separated by spaces
        columns (tuple[str, ...]): Columns to search across, combined into one text blob
        max_results (int): Maximum number of results to return (default: 100)

    Returns:
        pandas.DataFrame: Filtered DataFrame sorted by relevance score (highest first)
                         Empty DataFrame if no matches found

    Examples:
        >>> df = pd.DataFrame({'name': ['Ana Izquierdo'], 'job_title': ['Software Engineer'], 'location': ['Madrid']})
        >>> fuzzy_search_profiles(df, 'ana engineer')  # Returns profile with matches in name and job_title
        >>> fuzzy_search_profiles(df, 'ana izq', columns=('name',))  # Returns Ana Izquierdo first
    """
    if not search_query.strip():
        return df.head(0)

    # Check if we have at least one searchable column
    available_columns = [col for col in columns if col in df.columns]
    if not available_columns:
        return df.head(0)

    # Split search query into words and normalize
    search_words = [word.lower().strip() for word in re.split(r'\s+', search_query.strip()) if word.strip()]
    if not search_words:
        return df.head(0)

    results = []

    for idx, row in df.iterrows():
        # Combine all searchable field content for this profile
        profile_text = ' '.join([
            str(row.get(col, '')).lower().strip()
            for col in available_columns
        ]).strip()

        if not profile_text:
            continue

        # Split combined text into words for comparison
        profile_words = re.split(r'\s+', profile_text)

        # Calculate relevance score using multi-strategy matching
        # Each search word is matched against the combined profile text
        total_score = 0
        matched_words = 0

        for search_word in search_words:
            best_score = _best_word_score(search_word, profile_words)

            # Accumulate score if we found any match for this search word
            if best_score > 0:
                total_score += best_score
                matched_words += 1

        # Only include results that match at least one search word
        if matched_words > 0:
            # Apply final scoring bonuses for better ranking:

            # Bonus for matching multiple search words (encourages comprehensive matches)
            word_match_bonus = matched_words * 10

            # Bonus for having at least one exact word match (prioritizes precision)
            exact_bonus = 20 if any(
                any(search_word == profile_word.lower() for profile_word in profile_words)
                for search_word in search_words
            ) else 0

            final_score = total_score + word_match_bonus + exact_bonus
            results.append((idx, final_score, row))

    # Sort by score (descending) and return top results
    results.sort(key=lambda x: x[1], reverse=True)

    # Extract the rows and return as DataFrame
    if results:
        indices = [idx for idx, score, row in results[:max_results]]
        return df.loc[indices].copy()
    else:
        return df.head(0)


def fuzzy_search_names(df, search_query, max_results=50):
    """
    Perform intelligent fuzzy search on the ``name`` column only.

    Thin wrapper around :func:`fuzzy_search_profiles` restricted to the
    ``name`` column — see that function for the matching strategy details.

    Args:
        df (pandas.DataFrame): DataFrame containing a 'name' column to search
        search_query (str): Search string that can contain multiple words separated by spaces
        max_results (int): Maximum number of results to return (default: 50)

    Returns:
        pandas.DataFrame: Filtered DataFrame sorted by relevance score (highest first)
                         Empty DataFrame if no matches found

    Examples:
        >>> df = pd.DataFrame({'name': ['Ana Izquierdo', 'Juan Pérez', 'Ana García']})
        >>> fuzzy_search_names(df, 'ana izq')  # Returns Ana Izquierdo first
        >>> fuzzy_search_names(df, 'ana')      # Returns all Ana* names
    """
    return fuzzy_search_profiles(df, search_query, columns=('name',), max_results=max_results)


def save_to_excel(df, file_path):
    """Save DataFrame to Excel file."""
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
            # security-exempt: the extractor reads this workbook back as its own store, so a cell keeps its exact text
            df.to_excel(writer, sheet_name='Sheet1', index=False)
        return True
    except Exception:
        log.exception("Saving to Excel failed")
        st.error("Error saving to Excel. Details are in the console window.")
        return False


def update_existing_record(df, original_name, record_data):
    """Update an existing record by original name."""
    # Find the record by original name (case-insensitive)
    existing_mask = df['name'].str.lower() == original_name.lower() if 'name' in df.columns else pd.Series([False] * len(df))

    if existing_mask.any():
        # Update existing record
        idx = df[existing_mask].index[0]

        for key, value in record_data.items():
            if key in df.columns:
                # Handle date columns: ensure proper dtype conversion
                if key in DATE_COLUMNS:
                    # Convert value to datetime if it's not already NaT/None
                    if pd.notna(value) and value != '':
                        # Ensure the column is datetime dtype
                        if not pd.api.types.is_datetime64_any_dtype(df[key]):
                            df[key] = pd.to_datetime(df[key], errors='coerce')
                        # Convert value to Timestamp
                        if isinstance(value, str):
                            value = pd.to_datetime(value, errors='coerce')
                        elif not isinstance(value, pd.Timestamp):
                            value = pd.Timestamp(value) if value else pd.NaT
                    else:
                        value = pd.NaT

                df.at[idx, key] = value
        return df, "updated"
    else:
        return df, "not_found"


def reach_out_type_options(df, current=''):
    """Selectbox options: an empty choice, the distinct reach-out types in the data, and the record's own."""
    types = set(df['reach_out_type'].dropna().unique()) if 'reach_out_type' in df.columns else set()
    if current:
        types.add(current)
    return ['', *sorted(types)]


def apply_recontact_rule(new_contact_day, original_contact_day, revocation_date):
    """Return the revocation date to save: a new contact date clears it, with a notice when one was set."""
    is_new_day = pd.notna(new_contact_day) and (
        pd.isna(original_contact_day) or pd.Timestamp(new_contact_day) != pd.Timestamp(original_contact_day)
    )
    if not is_new_day:
        return revocation_date
    if pd.notna(revocation_date):
        st.info("ℹ️ Revocation date automatically cleared because a new contact date was set.")
    return None


def save_record_edit(df, data_path, original_name, record_data, original_record, success_message, action="update"):
    """Update the named record, write the workbook and log the edit to history under ``action``.

    Returns "saved", "not_found" or "failed"; the caller owns resetting its page state.
    """
    updated_df, result = update_existing_record(df, original_name, record_data)
    if result == "not_found":
        st.error("❌ Original record not found. It may have been deleted.")
        return "not_found"
    if not save_to_excel(updated_df, data_path):
        st.error("❌ Failed to save changes!")
        return "failed"
    st.success(success_message)
    log_history(record_data, action=action, original_data=original_record)
    return "saved"


def render_excel_formatting_section(data_path, button_key):
    """Render the "Excel Formatting" divider, blurb and Apply Formatting button."""
    st.divider()
    st.subheader("🎨 Excel Formatting")

    col_format_info, col_format_btn = st.columns([3, 1])

    with col_format_info:
        st.markdown("""
        Apply Excel formatting to convert URLs to hyperlinks and format columns.
        **Note:** This process takes ~60 seconds. Only click when you're done editing.
        """)

    with col_format_btn:
        if st.button("🎨 Apply Formatting", type="primary", width="stretch", key=button_key):
            json_path = Path(__file__).parent / "excel_format_spec.json"
            if not json_path.exists():
                st.error("❌ Format specification file not found!")
            else:
                with st.spinner("Applying Excel formatting... This may take up to 60 seconds."):
                    try:
                        if apply_excel_formatting(data_path, str(json_path)):
                            st.success("✅ Excel formatting applied successfully!")
                        else:
                            st.error("❌ Failed to apply Excel formatting. Check the logs for details.")
                    except Exception:
                        log.exception("Applying Excel formatting failed")
                        st.error("❌ Error applying Excel formatting. Details are in the console window.")


def generate_color_gradient(start_hex, end_hex, n):
    """Generate a gradient of n colors between start_hex and end_hex."""
    if n < 1:
        return []
    if n == 1:
        return [start_hex]

    def hex_to_rgb(h):
        return tuple(int(h.lstrip('#')[i:i + 2], 16) for i in (0, 2, 4))

    start_rgb = hex_to_rgb(start_hex)
    end_rgb = hex_to_rgb(end_hex)

    colors = []
    for i in range(n):
        ratio = i / (n - 1)
        rgb = tuple(int(start_rgb[j] + (end_rgb[j] - start_rgb[j]) * ratio) for j in range(3))
        colors.append('#{:02x}{:02x}{:02x}'.format(*rgb))

    return colors
