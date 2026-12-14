import streamlit as st

THEMES = {
    "Dark Glassmorphic (Default)": """
        :root {
            --bg-dark: #0b0f19;
            --card-bg: rgba(20, 27, 45, 0.7);
            --card-border: rgba(255, 255, 255, 0.08);
            --accent-blue: #3b82f6;
            --accent-purple: #8b5cf6;
            --text-primary: #f8fafc;
        }
        body { background-color: var(--bg-dark); color: var(--text-primary); }
    """,
    "Emerald Neon": """
        :root {
            --bg-dark: #051d14;
            --card-bg: rgba(6, 44, 30, 0.75);
            --card-border: rgba(16, 185, 129, 0.2);
            --accent-blue: #10b981;
            --accent-purple: #059669;
            --text-primary: #ecfdf5;
        }
        body { background-color: #051d14; color: #ecfdf5; }
        .stButton>button { background: linear-gradient(135deg, #10b981 0%, #059669 100%) !important; }
        .section-banner { border-left-color: #10b981 !important; }
    """,
    "Corporate Light Mode": """
        :root {
            --bg-dark: #f8fafc;
            --card-bg: #ffffff;
            --card-border: #e2e8f0;
            --accent-blue: #2563eb;
            --accent-purple: #4f46e5;
            --text-primary: #0f172a;
        }
        body { background-color: #f8fafc; color: #0f172a; }
        .metric-card { background: #ffffff !important; border: 1px solid #cbd5e1 !important; color: #0f172a !important; }
        .metric-value { background: linear-gradient(180deg, #0f172a 0%, #334155 100%) !important; -webkit-background-clip: text !important; -webkit-fill-color: transparent !important; }
        .section-banner { background: #f1f5f9 !important; color: #0f172a !important; border-left-color: #2563eb !important; }
        .section-banner h2 { color: #0f172a !important; }
    """
}

def apply_theme(theme_name):
    css = THEMES.get(theme_name, THEMES["Dark Glassmorphic (Default)"])
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)
