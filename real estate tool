import streamlit as st
import pandas as pd
from urllib.parse import quote_plus
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

st.set_page_config(page_title="Free RE Skip Trace + Comps + ARV", page_icon="🏠", layout="wide", initial_sidebar_state="expanded")

st.markdown("""
<style>
    .stApp {background-color: #0e1117; color: #fafafa;}
    .stButton>button {background-color: #1f77b4; color: white; border-radius: 8px; height: 3em; width: 100%;}
    .stTextInput>div>div>input {background-color: #262730; color: white;}
    h1, h2, h3 {color: #4fc3f7;}
    .stAlert {background-color: #1e1e2f;}
    @media (max-width: 768px) {.stButton>button {height: 2.8em; font-size: 1em;}}
</style>
""", unsafe_allow_html=True)

st.title("🏠 Free US Property Skip-Trace + Comps + ARV Tool")
st.caption("100% free • Public sources only • Ready for GitHub • No paid APIs required")

ASSESSOR_LINKS = {
    "CA": {
        "Riverside": "https://www.rivcoview.com/",
        "Los Angeles": "https://portal.assessor.lacounty.gov/",
        "San Bernardino": "https://www.sbcounty.gov/assessor/",
        "Orange": "https://www.ocgov.com/gov/assessor/",
        "San Diego": "https://arcc.sdcounty.ca.gov/",
        "Sacramento": "https://assessor.saccounty.gov/",
        "default": "https://www.google.com/search?q={city}+{state}+county+assessor+property+search"
    },
    "TX": {
        "Harris": "https://www.hcad.org/",
        "Dallas": "https://www.dallascad.org/",
        "Tarrant": "https://www.tad.org/",
        "Travis": "https://www.traviscad.org/",
        "Bexar": "https://www.bcad.org/",
        "default": "https://www.google.com/search?q={city}+{state}+appraisal+district"
    },
    "FL": {
        "Miami-Dade": "https://www.miamidade.gov/pa/",
        "Broward": "https://www.bcpa.net/",
        "Palm Beach": "https://www.pbcgov.org/papa/",
        "Orange": "https://www.ocpafl.org/",
        "Hillsborough": "https://www.hcpafl.org/",
        "default": "https://www.google.com/search?q={city}+{state}+property+appraiser"
    },
    "NY": {
        "New York": "https://a836-pts-access.nyc.gov/care/search/commonsearch.aspx?mode=address",
        "default": "https://www.google.com/search?q={city}+{state}+tax+assessor"
    },
    "default": "https://www.google.com/search?q={city}+{state}+county+assessor+OR+appraisal+OR+property+search"
}

def get_assessor_link(city: str, state: str) -> str:
    state = state.upper()
    city_lower = city.lower()
    if state in ASSESSOR_LINKS:
        state_dict = ASSESSOR_LINKS[state]
        for key, url in state_dict.items():
            if key.lower() in city_lower or city_lower in key.lower():
                return url
        if "default" in state_dict:
            return state_dict["default"].format(city=quote_plus(city), state=state)
    return ASSESSOR_LINKS["default"].format(city=quote_plus(city), state=state)

def make_skip_trace_links(owner: str, city: str = "", state: str = "") -> dict:
    query = f"{owner} {city} {state}".strip()
    encoded = quote_plus(query)
    return {
        "TruePeopleSearch": f"https://www.truepeoplesearch.com/results?name={encoded}",
        "FastPeopleSearch": f"https://www.fastpeoplesearch.com/name/{encoded.replace(' ', '-')}",
        "ThatsThem": f"https://thatsthem.com/name/{encoded}",
        "Whitepages": f"https://www.whitepages.com/name/{encoded}",
        "Google": f"https://www.google.com/search?q={encoded}+phone+OR+email",
        "Facebook": f"https://www.facebook.com/search/top?q={encoded}",
    }

def make_comps_links(city: str, state: str, zip_code: str = "") -> dict:
    return {
        "Redfin Sold (last 3 months)": f"https://www.redfin.com/city/{quote_plus(city)}/{state}/filter/include=sold-3mo,property-type=house",
        "Zillow Recently Sold": f"https://www.zillow.com/{quote_plus(city.lower().replace(' ', '-'))}-{state.lower()}/sold/",
        "Realtor.com Sold": f"https://www.realtor.com/realestateandhomes-search/{quote_plus(city)}_{state}/show-recently-sold",
    }

def create_excel_with_hyperlinks(df: pd.DataFrame) -> BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = "Skip Trace Results"
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if isinstance(value, str) and value.startswith("http"):
                cell.hyperlink = value
                cell.font = Font(color="0563C1", underline="single")
                cell.value = "Open Link"
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column].width = min(max_length + 2, 45)
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

tab1, tab2, tab3 = st.tabs(["🔍 Single Property", "📂 Bulk CSV", "📈 ARV Calculator"])

with tab1:
    st.subheader("Single Property Lookup")
    col1, col2 = st.columns(2)
    with col1:
        address = st.text_input("Street Address", placeholder="20344 Stanford Ave", key="addr")
        city = st.text_input("City", placeholder="Riverside", key="city")
        state = st.text_input("State (2-letter)", placeholder="CA", max_chars=2, key="state").upper()
        zip_code = st.text_input("ZIP (optional)", placeholder="92507", key="zip")
    with col2:
        owner = st.text_input("Owner Name (from Assessor)", placeholder="John Smith or ABC LLC", key="owner")
        st.info("💡 First look up the property on the county assessor to get the exact owner name.")
    if st.button("Generate Free Links", type="primary", key="gen1"):
        if not city or not state:
            st.error("City and State are required.")
        else:
            st.success("✅ Links generated")
            st.markdown("### 📋 County Assessor")
            assessor_url = get_assessor_link(city, state)
            st.markdown(f"**Direct / Search Link:** [Open Assessor Portal]({assessor_url})")
            if owner:
                st.markdown("### 🔍 Skip Trace Links (Free)")
                links = make_skip_trace_links(owner, city, state)
                for name, url in links.items():
                    st.markdown(f"- **{name}** → [Open]({url})")
            else:
                st.warning("Enter Owner Name above to generate phone/email links.")
            st.markdown("### 📊 Sold Comps")
            comps = make_comps_links(city, state, zip_code)
            for name, url in comps.items():
                st.markdown(f"- **{name}** → [Open]({url})")
            st.markdown("---")
            st.markdown("""
            **Recommended Workflow**  
            1. Click Assessor link → find exact owner + mailing address  
            2. Paste owner name and regenerate  
            3. Use people-search links for phones/emails  
            4. Pull sold comps on Redfin/Zillow (last 3–6 months, similar size)  
            5. Verify prices on county recorder when possible
            """)

with tab2:
    st.subheader("Bulk Mode – Upload CSV")
    st.markdown("Required columns: `address`, `city`, `state`  
Optional: `owner`")
    uploaded_file = st.file_uploader("Upload CSV", type=["csv"], key="bulk")
    if uploaded_file:
        try:
            df = pd.read_csv(uploaded_file)
            st.write("Preview:")
            st.dataframe(df.head(10), use_container_width=True)
            if st.button("Process Bulk List", type="primary"):
                results = []
                for _, row in df.iterrows():
                    owner = str(row.get("owner", "")).strip()
                    city = str(row.get("city", "")).strip()
                    state = str(row.get("state", "")).strip().upper()
                    address = str(row.get("address", "")).strip()
                    item = {
                        "Address": address,
                        "City": city,
                        "State": state,
                        "Owner": owner,
                        "Assessor": get_assessor_link(city, state)
                    }
                    if owner:
                        links = make_skip_trace_links(owner, city, state)
                        item["TruePeopleSearch"] = links["TruePeopleSearch"]
                        item["FastPeopleSearch"] = links["FastPeopleSearch"]
                        item["Google"] = links["Google"]
                        item["Whitepages"] = links["Whitepages"]
                    results.append(item)
                result_df = pd.DataFrame(results)
                st.success(f"Processed {len(result_df)} properties")
                st.dataframe(result_df, use_container_width=True)
                excel_buffer = create_excel_with_hyperlinks(result_df)
                st.download_button(label="📥 Download Excel (with clickable links)", data=excel_buffer, file_name="free_skip_trace_results.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                csv = result_df.to_csv(index=False)
                st.download_button(label="📄 Download CSV", data=csv, file_name="free_skip_trace_results.csv", mime="text/csv")
        except Exception as e:
            st.error(f"Error: {e}")

with tab3:
    st.subheader("📈 Conservative ARV Calculator (97% Safety Factor)")
    st.caption("Designed for hard-money / flip deals – uses your comps")
    st.markdown("#### Subject Property")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        subj_sqft = st.number_input("Subject Sq Ft", min_value=100, value=1500, step=50)
    with c2:
        subj_beds = st.number_input("Beds", min_value=1, value=3)
    with c3:
        subj_baths = st.number_input("Baths", min_value=1.0, value=2.0, step=0.5)
    with c4:
        safety = st.slider("Safety Factor %", 90, 100, 97) / 100
    st.markdown("#### Enter 3–5 Sold Comps (renovated preferred)")
    st.caption("Only closed sales. Adjust for size/condition yourself before entering price.")
    comps_data = []
    for i in range(1, 6):
        with st.expander(f"Comp #{i}", expanded=(i <= 3)):
            col_a, col_b, col_c = st.columns(3)
            with col_a:
                price = st.number_input(f"Sold Price #{i}", min_value=0, value=0, step=1000, key=f"p{i}")
            with col_b:
                sqft = st.number_input(f"Sq Ft #{i}", min_value=0, value=0, step=50, key=f"s{i}")
            with col_c:
                notes = st.text_input(f"Notes #{i}", placeholder="Renovated, same neighborhood", key=f"n{i}")
            if price > 0 and sqft > 0:
                comps_data.append({"price": price, "sqft": sqft, "notes": notes})
    if st.button("Calculate Conservative ARV", type="primary"):
        if len(comps_data) < 3:
            st.warning("Enter at least 3 comps for a reliable estimate.")
        else:
            pps = [c["price"] / c["sqft"] for c in comps_data]
            avg_pps = sum(pps) / len(pps)
            raw_arv = avg_pps * subj_sqft
            conservative_arv = raw_arv * safety
            st.success("ARV Calculated")
            colx, coly, colz = st.columns(3)
            with colx:
                st.metric("Average $/SqFt", f"${avg_pps:,.0f}")
            with coly:
                st.metric("Raw ARV", f"${raw_arv:,.0f}")
            with colz:
                st.metric(f"Conservative ARV ({int(safety*100)}%)", f"${conservative_arv:,.0f}")
            st.markdown("#### Comp Summary")
            summary_df = pd.DataFrame(comps_data)
            summary_df["$/SqFt"] = (summary_df["price"] / summary_df["sqft"]).round(0)
            st.dataframe(summary_df, use_container_width=True)
            st.info("""
            **How this works**  
            - Average price per square foot from your comps  
            - Applied to subject square footage  
            - Multiplied by safety factor (default 97% for hard-money deals)  
            - Always adjust comps manually for condition, lot, location, upgrades before entering
            """)

st.markdown("---")
st.markdown("""
**Free Tool Notes**  
- Uses only public free sources (TruePeopleSearch, county assessors, Redfin, Zillow, etc.)  
- No data is stored or sent to any server – everything runs in your browser / local machine  
- For high volume, paid skip-tracing becomes more efficient  
- Always comply with TCPA and local privacy laws when contacting owners  

Made for investors who prefer free, transparent tools.
""")
