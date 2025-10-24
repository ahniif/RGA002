import streamlit as st
import pandas as pd
from collections import OrderedDict
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
from docx.oxml.ns import qn # New import for finding elements

# --- Configuration and Lists (No change to vessel/type lists) ---

st.set_page_config(
    page_title="Vessel Inspection Report Form (Template Load Fixed)",
    layout="wide"
)

# 1. VESSEL NAME LIST
vessel_list_raw = """
MV NAZIHA
MV AMMAR
MV NAMEERA
MV ARFIANIE AYU
MV SAMI
MV KAREEM
MV NADHIF
MV KAYSAN
MV ABDUL HAMID
MV NASHALINA
MV GUNALEILA
MV NUR AWLIYA
MV NATASCHA
MV SARAH S
MV MARIA NASHWAH
MV ZALEHA FITRAT
MV HAMMADA
MV KAMADIYA
MV MUBASYIR
MV MUHASYIR
MV MUNQIDZ
MV MUHARRIK
MV MUMTAZ
MV UNITAMA LILY
MT SIL EXPRESS
MT KENCANA EXPRESS
MV RIMBA EMPAT
MV MUADZ
MV MUNIF
MV RAFA
MT BIO EXPRESS
MV NOUR MUSHTOFA
MV FEIZA
MV MURSYID
MV AFKAR
MT SELUMA EXPRESS
MV. AMOLONGO EMRAN
MV. NIMAOME EMRAN
MV. SYABIL EMRAN
"""

vessel_names = sorted(list(set([
    name.strip().upper().replace('MV.', 'MV')
    for name in vessel_list_raw.strip().split('\n')
    if name.strip().upper().startswith('MV')
])))

# 2. VESSEL TYPE LIST
vessel_types = ["GENERAL CARGO SHIP", "BULK CARRIER", "OIL TANKER", "CONTAINER SHIP", "CHEMICAL TANKER", "PASSENGER SHIP", "FISHING VESSEL", "TUG BOAT"]
vessel_types_caps = [vt.upper() for vt in vessel_types]

# --- MODIFIED: DOCUMENTATION/PHOTO DESCRIPTION LIST STRUCTURE ---

# 3. DOCUMENTATION/PHOTO DESCRIPTION LIST (NEW STRUCTURE)
# The format is: "Base Name": Required Count
required_documentation_groups = OrderedDict([
    ("Haluan", 4),
    ("Kondisi Lambung", 6),
    ("Mooring Equipment", 4),
    ("Anchoring Machinery", 1), # Assuming 1 if not specified
    ("Bollard", 1), # Assuming 1 if not specified
    ("Liferaft depan", 1), # Assuming 1 if not specified
    ("Bosun Store", 8),
    ("Combination Ladder kiri", 1),
    ("Combination Ladder kanan", 1),
    ("Palka 1", 4),
    ("Palka 2", 4),
    ("Palka 3", 4),
    ("Palka 4", 4),
    ("Palka 5", 4),
    ("Palka 6", 4),
    ("Palka 7", 4),
    ("Akomodasi", 10),
    ("buritan", 4),
    ("Anjungan", 10),
    ("fire control panel anjungan", 1),
    ("lifeboat kiri", 1),
    ("lifeboat kanan", 1),
    ("rescue boat", 1),
    ("liferaft kiri", 1),
    ("liferaft kanan", 1),
    ("CO2 Room", 1),
    ("CO2", 1),
    ("Fire Control Station", 1),
    ("Quick Closing Valve", 1),
    ("Hyper mist fire fighting system", 1),
    ("emergency fire pump", 1),
    ("emergency generator", 2), # Assuming 2 from original list structure (emergency generator, emergency generator)
    ("main engine", 8),
    ("aux engine", 1),
    ("aux engine 1", 1),
    ("aux engine 2", 1),
    ("aux engine 3", 1),
    ("engine control room", 6), # Combined (engine control room, engine control room (6/6))
    ("Accom Air Cond", 1),
    ("steering gear", 1),
    ("hydraulic deck machinery", 1),
    ("ballast valve hydraulic unit", 1),
    ("aux boiler", 1),
    ("incinerator", 1),
    ("waste oil tank", 1),
    ("ae lo tank", 1),
    ("MAC", 1),
    ("air reservoir", 1),
    ("hydrophore", 1),
    ("bwts", 1),
    ("fwg", 1),
    ("sewage treatment", 1),
    ("cascade tank", 1),
    ("pre heater", 1),
    ("fo heater", 1),
    ("me jacket cooling pump", 1),
    ("fo backwash filter", 1),
    ("lo backwash filter", 1),
    ("me lo cooler", 1),
    ("jacket cooler", 1),
    ("fo purifier", 1),
    ("lo purifier", 1),
    ("purifier area", 1),
    ("sw cooling pump", 1),
    ("store room", 1),
    ("workshop", 1),
    ("ows", 1),
    ("stern tube lo cooler", 1),
    ("stern tube lo pump", 1),
    ("ballast pump", 1),
    ("engine room tank top", 1),
])

documentation_map = OrderedDict()
sort_index_counter = 0

# Generate a unique entry for every required photo slot
for raw_name, count in required_documentation_groups.items():
    name = raw_name.strip().upper()
    for i in range(1, count + 1):
        # The 'unique_key' is what's used in Streamlit's session state and used_unique_keys set
        # The format is RAW_NAME_INDEX, e.g., MAIN ENGINE_1, MAIN ENGINE_2, etc.
        unique_key = f"{name}_{i}"
        
        # The 'output_name' is what goes into the final DOCX, which is just the base name
        output_name_for_docx = name 
        
        # The 'display_name' is what the user sees in the dropdown, e.g., "Main Engine (8/8)"
        # We store the base and max count to rebuild the display name later
        documentation_map[unique_key] = {
            "sort_index": sort_index_counter,
            "raw_name": output_name_for_docx,
            "group_name": name, 
            "max_count": count,
            "unique_key": unique_key
        }
        sort_index_counter += 1

documentation_options_unique = sorted(documentation_map.keys()) # List of all unique keys: MAIN ENGINE_1, MAIN ENGINE_2, etc.


# Session state management (add/remove rows)
def add_documentation_row():
    st.session_state.doc_rows += 1

def remove_documentation_row():
    if st.session_state.doc_rows > 1:
        i = st.session_state.doc_rows - 1
        # Keys to delete must be checked
        for key in [f"photo_upload_{i}", f"photo_desc_{i}"]:
            if key in st.session_state:
                del st.session_state[key]
        st.session_state.doc_rows -= 1

if 'doc_rows' not in st.session_state:
    st.session_state.doc_rows = 2

# --- CORE DOCX MANIPULATION FUNCTION (UNCHANGED, but included for completeness) ---

def replace_and_append_to_template(template_file_stream, report_data, doc_df):
    """
    Loads the template DOCX file, replaces placeholders, and appends the
    documentation table at the *DOKUMENTASI* marker.
    """
    # Load the document from the uploaded file stream
    document = Document(template_file_stream)
    
    # 1. Prepare Data and Placeholders
    placeholder_mapping = {
        '*VESSEL*': report_data["VESSEL NAME"],
        '*IMO*': report_data["IMO NO"],
        '*TYPE*': report_data["VESSEL TYPE"],
        '*CALLSIGN*': report_data["CALL SIGN"],
        '*PLACEDATE*': report_data["PLACE AND DATE SURVEY"],
        '*MASTER*': report_data["MASTER NAME"],
        '*SURVEYOR*': report_data["SURVEYOR NAME"],
    }
    
    # --- Helper function to find and replace text in an element ---
    def replace_text_in_element(element, mapping):
        if hasattr(element, 'text'):
            for key, value in mapping.items():
                if key in element.text:
                    element.text = element.text.replace(key, value)

    # --- Find and replace placeholders in the main document body ---
    for p in document.paragraphs:
        # Check for the DOKUMENTASI marker before replacing (since we use it as insertion point)
        if '*DOKUMENTASI*' in p.text:
            # Found the DOKUMENTASI insertion point.
            insert_point_p = p._element
            # Clear the paragraph text so the tag is gone, but the paragraph element remains
            p.text = '' 
        else:
            replace_text_in_element(p, placeholder_mapping)

    # --- Find and replace placeholders in all tables (e.g., the Vessel Particulars table) ---
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_text_in_element(p, placeholder_mapping)

    # 2. Insert DOKUMENTASI Table
    
    if 'insert_point_p' in locals():
        # Create the DOKUMENTASI table dynamically
        new_table = document.add_table(rows=1, cols=2)
        new_table.style = 'Table Grid'
        
        col_width = Inches(3.25)
        new_table.columns[0].width = col_width
        new_table.columns[1].width = col_width

        # Header Row
        new_table.rows[0].cells[0].text = 'PICTURE'
        new_table.rows[0].cells[1].text = 'PICTURE'
        
        num_photos = len(doc_df)
        
        for i in range(0, num_photos, 2):
            row = new_table.add_row().cells # First row: Pictures
            row_desc = new_table.add_row().cells # Second row: Descriptions

            # Photo 1 (Left Column)
            if i < num_photos:
                photo1_data = doc_df.iloc[i]
                file_object1 = photo1_data['File Object']
                if file_object1:
                    try:
                        file_object1.seek(0)
                        run1 = row[0].paragraphs[0].add_run()
                        run1.add_picture(file_object1, width=Inches(3.0))
                        row[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    except Exception as e:
                        row[0].text = f"Photo Error: {e}"
                
                row_desc[0].paragraphs[0].add_run(photo1_data['Output Name']).bold = True
                row_desc[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Photo 2 (Right Column)
            if i + 1 < num_photos:
                photo2_data = doc_df.iloc[i + 1]
                file_object2 = photo2_data['File Object']
                if file_object2:
                    try:
                        file_object2.seek(0)
                        run2 = row[1].paragraphs[0].add_run()
                        run2.add_picture(file_object2, width=Inches(3.0))
                        row[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    except Exception as e:
                        row[1].text = f"Photo Error: {e}"
                
                row_desc[1].paragraphs[0].add_run(photo2_data['Output Name']).bold = True
                row_desc[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Clear unused cells if last photo is odd
            if i + 1 == num_photos:
                 row[1].text = "" 
                 row_desc[1].text = "" 

        # Reposition the newly created table (using element manipulation)
        new_table_element = new_table._tbl
        insert_point_p.addnext(new_table_element)
        
        # NOTE: We skip removing the insert_point_p element to keep the surrounding structure intact
        # and prevent potential crashes with complex document layouts.
    
    # 3. Save the modified document
    buffer = BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer

# --- Streamlit Form Layout ---

st.title("🚢 Vessel Inspection Report Form")
st.markdown("---")

## 📄 Template Upload

# NEW: Uploader for the Word Template
uploaded_template = st.file_uploader(
    "Upload your **Inspection Report Template.docx**",
    type="docx",
    key="template_upload"
)

st.markdown("---")

## Vessel and Survey Particulars

col1, col2 = st.columns(2)

with col1:
    selected_vessel = st.selectbox("VESSEL NAME:", options=["SELECT VESSEL"] + vessel_names, key="vessel_name")
    imo_no = st.text_input("IMO NO:", key="imo_no").upper()
    call_sign = st.text_input("CALL SIGN:", key="call_sign").upper()
    master_name = st.text_input("MASTER NAME:", key="master_name").upper()

with col2:
    selected_type = st.selectbox("VESSEL TYPE:", options=["SELECT TYPE"] + vessel_types_caps, key="vessel_type")
    
    st.markdown("PLACE AND DATE SURVEY:")
    survey_place = st.text_input("Place", key="survey_place").upper()
    # Ensure date is a string when stored in report_data to prevent complex formatting issues
    survey_date = st.date_input("Date", key="survey_date", value=pd.to_datetime('today')) 
    
    surveyor_name = st.text_input("SURVEYOR NAME:", key="surveyor_name").upper()

st.markdown("---")

## Documentation

st.header("📸 Documentation & Photo Evidence")
st.caption("The count (e.g., 6/8) shows uploaded photos out of the required total for that category. Once maxed out (e.g., 8/8), the option is removed from the list.")

col_btn1, col_btn2 = st.columns([1, 10])
with col_btn1:
    st.button("➕ ADD PHOTO ROW", on_click=add_documentation_row)
with col_btn2:
    st.button("➖ REMOVE LAST ROW", on_click=remove_documentation_row)

documentation_data = []
# This will track the raw unique keys that have been selected in the entire form
all_selected_unique_keys = set() 
# This will track which keys ALSO have an uploaded file
uploaded_unique_keys = set() 
# This dictionary will hold the count of uploaded files per group, e.g., {"MAIN ENGINE": 2}
uploaded_count_per_group = {}

# Pre-fill initial uploaded_count_per_group and all_selected_unique_keys by iterating over session state
for i in range(st.session_state.doc_rows):
    unique_key = st.session_state.get(f"photo_desc_{i}")
    uploaded_file = st.session_state.get(f"photo_upload_{i}")
    
    if unique_key and unique_key != "SELECT DESCRIPTION" and unique_key in documentation_map:
        all_selected_unique_keys.add(unique_key)
        
        if uploaded_file is not None:
            uploaded_unique_keys.add(unique_key)
            group_name = documentation_map[unique_key]['group_name']
            uploaded_count_per_group[group_name] = uploaded_count_per_group.get(group_name, 0) + 1

# --- Function to build the user-facing display name for the dropdown ---
def get_display_name(unique_key, uploaded_count_per_group):
    if unique_key not in documentation_map:
        return unique_key 
        
    group_name = documentation_map[unique_key]['group_name']
    max_count = documentation_map[unique_key]['max_count']
    current_count = uploaded_count_per_group.get(group_name, 0)
    
    # Format: BASE_NAME (CURRENT/MAX)
    return f"{group_name.title()} ({current_count}/{max_count})"


doc_container = st.container()

with doc_container:
    # Header display for the Streamlit app (unchanged)
    st.markdown("""
        <style>
        .header-col { padding: 10px 0; font-weight: bold; text-align: center; border-bottom: 2px solid #ccc; }
        </style>
        """, unsafe_allow_html=True)
        
    st.markdown(
        f"""
        <div style='display: flex; gap: 10px;'>
            <div class='header-col' style='width: 30%;'>PHOTO UPLOAD</div>
            <div class='header-col' style='width: 70%;'>PHOTO DESCRIPTION ({len(all_selected_unique_keys)} items selected)</div>
        </div>
        """, unsafe_allow_html=True
    )
    
    # --- Dynamic Row Generation Loop ---
    # The loop MUST be re-run after the initial pass to ensure all options are correct
    
    # --- STEP 1: Determine the list of currently available options for selection ---
    # This list contains unique_keys (e.g., MAIN ENGINE_1, MAIN ENGINE_2) that are:
    # 1. Not currently selected anywhere else (in `all_selected_unique_keys`), OR
    # 2. The key currently selected in the box being rendered (to keep the selection stable).

    # The outer dictionary will map the display name (e.g. "Main Engine (6/8)") 
    # to the list of unique keys that fall under that group name and are *AVAILABLE* for selection.
    available_display_options_map = {} 
    
    # Iterate over all possible unique keys
    for unique_key, details in documentation_map.items():
        group_name = details['group_name']
        max_count = details['max_count']
        
        # Check if the photo requirement is already met for this group (only if a file is uploaded)
        # We only want to remove it if max_count photos have been uploaded
        is_group_full = uploaded_count_per_group.get(group_name, 0) >= max_count
        
        # Check if this specific unique_key slot is already used AND has an uploaded file
        # We also need to check if the specific slot is currently selected in any other row
        
        # If the unique_key has not been selected AND the group is not full, it's a candidate
        if unique_key not in all_selected_unique_keys and not is_group_full:
            # Get the display name *before* selection
            display_name = get_display_name(unique_key, uploaded_count_per_group)
            
            # Append the unique_key (e.g., MAIN ENGINE_3) to the list for that display name
            if display_name not in available_display_options_map:
                available_display_options_map[display_name] = []
                
            available_display_options_map[display_name].append(unique_key)


    # --- STEP 2: Render Rows ---
    for i in range(st.session_state.doc_rows):
        current_upload_key = f"photo_upload_{i}"
        current_description_key = f"photo_desc_{i}"
        
        # Get the unique key currently selected in this box (e.g., MAIN ENGINE_2)
        current_selection_unique_key = st.session_state.get(current_description_key, "SELECT DESCRIPTION")
        
        selectbox_options = ["SELECT DESCRIPTION"]
        
        # If the current selection is a valid unique key, we must add its *display name* # back into the options list for this specific row so the selection doesn't disappear.
        if current_selection_unique_key in documentation_map:
            current_selection_details = documentation_map[current_selection_unique_key]
            current_group_name = current_selection_details['group_name']
            
            # Re-calculate the current group's photo count for *this row's display*
            # The count includes the currently selected photo *if* it has been uploaded
            count_for_display = uploaded_count_per_group.get(current_group_name, 0)
            
            # Since the global uploaded_count_per_group *already* includes this row's uploaded file (if any),
            # we just use the global display name.
            current_display_name = get_display_name(current_selection_unique_key, uploaded_count_per_group)

            # Add the current selection's display name to the start of the list
            selectbox_options.append(current_display_name)
            
        # Add all other *available* display options
        selectbox_options.extend(sorted(available_display_options_map.keys()))
        
        # Remove duplicates while preserving order
        selectbox_options = list(OrderedDict.fromkeys(selectbox_options))
        
        # Set the index for the box: if a photo is selected, set to its position, else 0 (SELECT DESCRIPTION)
        current_index = 0
        if current_selection_unique_key in documentation_map:
            # Try to find the calculated display name for this unique key
            calculated_display_name = get_display_name(current_selection_unique_key, uploaded_count_per_group)
            try:
                current_index = selectbox_options.index(calculated_display_name)
            except ValueError:
                # Fallback if for some reason the name isn't in the list (shouldn't happen with the logic above)
                pass

        col_img, col_desc = st.columns([3, 7])
        
        with col_img:
            uploaded_file = st.file_uploader(
                f"Photo {i+1}", 
                type=['jpg', 'jpeg', 'png'], 
                key=current_upload_key,
                label_visibility="collapsed"
            )
        
        with col_desc:
            # The user selects a DISPLAY NAME (e.g., "Main Engine (6/8)")
            selected_display_name = st.selectbox(
                f"Description {i+1}",
                options=selectbox_options,
                key=f"selection_display_{i}", # Unique key for the display box
                index=current_index,
                label_visibility="collapsed"
            )
        
        # --- Crucial Logic to map Display Name back to Unique Key ---
        final_unique_key_for_storage = "SELECT DESCRIPTION"
        final_output_name = None
        
        if selected_display_name in available_display_options_map:
            # If the user selected an AVAILABLE option, assign the first available unique key for that group
            final_unique_key_for_storage = available_display_options_map[selected_display_name][0]
        
        elif current_selection_unique_key in documentation_map and selected_display_name == get_display_name(current_selection_unique_key, uploaded_count_per_group):
            # If the user kept their existing selection
            final_unique_key_for_storage = current_selection_unique_key
            
        elif selected_display_name == "SELECT DESCRIPTION":
            # If the user chose the default placeholder
            final_unique_key_for_storage = "SELECT DESCRIPTION"

        else:
            # This handles the case where the user changes the selection to another display name 
            # that was originally available but is now selected by a lower-indexed row.
            # We need a robust way to map the display name back to a unique key.
            # This is complex because multiple unique_keys map to one display_name.
            # For simplicity and to avoid cascading state changes in Streamlit,
            # we will assume the user's *true* selection is stored in a hidden state 
            # and only update it if the display selection *changes*.
            
            # Since Streamlit reruns on state change, the logic should naturally correct
            # the unique key. The most robust way is to re-run the loop (which is what Streamlit does)
            # and rely on the hidden state `photo_desc_{i}` to track the *actual* unique key.
            pass


        # If the display selection changed, we update the hidden unique key
        if selected_display_name != "SELECT DESCRIPTION":
            # Find the group name from the display name for the new selection
            group_name_from_display = selected_display_name.split(" (")[0].upper()
            
            # If the new selection is an option in the map, use the first available unique key
            # Otherwise, it must be the existing selection (handled by the block above)
            new_unique_key = None
            for key, details in documentation_map.items():
                if details['group_name'] == group_name_from_display and key not in all_selected_unique_keys:
                     # This key is available for this group
                     new_unique_key = key
                     break
            
            # If we found an available key for the group, use it.
            if new_unique_key and new_unique_key != current_selection_unique_key:
                st.session_state[current_description_key] = new_unique_key
                final_unique_key_for_storage = new_unique_key
            
            # If the user kept the old selection, ensure the hidden state is also kept.
            elif current_selection_unique_key != "SELECT DESCRIPTION" and selected_display_name == get_display_name(current_selection_unique_key, uploaded_count_per_group):
                final_unique_key_for_storage = current_selection_unique_key

            # Fallback: if a full group name was selected but no unique key is available,
            # this shouldn't happen but we need a safe key.
            else:
                 final_unique_key_for_storage = current_selection_unique_key


        # Re-set the actual unique key in the hidden state *after* the user's visible selection
        # This is where the actual unique key (MAIN ENGINE_1, MAIN ENGINE_2) is tracked.
        # This is the key that prevents duplicates.
        if selected_display_name != "SELECT DESCRIPTION":
             # We must find the correct unique key to store in the session state
             # If a new selection was made, it will be the *first available* for that group.
             # If the old selection was kept, it will be the old key.
             
             # If the unique key is still the initial 'SELECT DESCRIPTION' placeholder, but a real display name was selected,
             # we need to assign a new unique key from the available map.
             if st.session_state.get(current_description_key, "SELECT DESCRIPTION") == "SELECT DESCRIPTION" and selected_display_name != "SELECT DESCRIPTION":
                group_name_from_display = selected_display_name.split(" (")[0].upper()
                
                # Find the first available unique key for this group
                found_key = None
                for key, details in documentation_map.items():
                    if details['group_name'] == group_name_from_display and key not in all_selected_unique_keys:
                        found_key = key
                        break
                
                if found_key:
                    st.session_state[current_description_key] = found_key
                    final_unique_key_for_storage = found_key
                else:
                    # Keep the old key if a new one can't be found (e.g., if another row took it)
                    final_unique_key_for_storage = current_selection_unique_key


        # FINAL DATA GATHERING FOR REPORT GENERATION
        if final_unique_key_for_storage != "SELECT DESCRIPTION":
            mapping = documentation_map.get(final_unique_key_for_storage, {})
            
            # Only add to the final list if a file is actually uploaded
            if uploaded_file is not None:
                documentation_data.append({
                    "Sort Index": mapping.get("sort_index"),
                    "Output Name": mapping.get("raw_name"), # This is the base name (e.g., MAIN ENGINE)
                    "Dropdown Selection": final_unique_key_for_storage,
                    "File Uploaded": "Yes",
                    "File Object": uploaded_file 
                })


st.markdown("---")

## Generate Report

if st.button("GENERATE WORD REPORT (DOCX)"):
    
    if not uploaded_template:
        st.error("Please upload your **Inspection Report Template.docx** first to proceed.")
        st.stop()
        
    if selected_vessel == "SELECT VESSEL" or selected_type == "SELECT TYPE":
        st.error("Please select a **VESSEL NAME** and **VESSEL TYPE**.")
        st.stop()
    
    # 1. Filter and Sort Data
    valid_documentation = [d for d in documentation_data if d['File Uploaded'] == "Yes" and d['Output Name'] is not None]

    if not valid_documentation:
           st.warning("Please upload at least one photo and select a description before generating the report.")
           st.stop()
           
    doc_df = pd.DataFrame(valid_documentation)
    doc_df = doc_df.sort_values(by="Sort Index").reset_index(drop=True)
        
    # 2. Collect Report Metadata
    report_data = {
        "VESSEL NAME": selected_vessel,
        "IMO NO": imo_no,
        "VESSEL TYPE": selected_type,
        "CALL SIGN": call_sign,
        "PLACE AND DATE SURVEY": f"{survey_place}, {survey_date.strftime('%Y-%m-%d')}", # Format date as string
        "MASTER NAME": master_name,
        "SURVEYOR NAME": surveyor_name,
    }
    
    with st.spinner('Loading template and generating report document...'):
        # 3. Generate DOCX file by loading the uploaded template
        docx_buffer = replace_and_append_to_template(uploaded_template, report_data, doc_df)
    
    # 4. Provide Download Link
    st.success(f"Report for {selected_vessel} generated successfully! Download your file below.")
    
    file_name = f"Inspection_Report_{selected_vessel}_{survey_date.strftime('%Y-%m-%d')}.docx".replace(" ", "_")

    st.download_button(
        label="⬇️ Download Inspection Report (DOCX)",
        data=docx_buffer,
        file_name=file_name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )