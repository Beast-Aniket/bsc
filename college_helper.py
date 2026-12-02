import college_master

# Known default addresses for commonly referenced colleges (e.g. from the sample document)
KNOWN_ADDRESSES = {
    '399': "Vaibhavwadi, At. Post. Tal. Vaibhavwadi, Dist.\nSindhudurga 416810",
}

def get_all_colleges():
    """Returns the full college master dictionary."""
    return college_master.college_master

def get_college_by_code(code: str):
    """
    Returns (name_en, name_mr, default_address) for the given college code.
    """
    clean_code = str(code).strip()
    data = college_master.get_college_by_no(clean_code)
    name_en = data.get('COLL_NAME', '').strip()
    name_mr = data.get('COLL_NAMEM', '').strip()
    address = KNOWN_ADDRESSES.get(clean_code, "")
    return name_en, name_mr, address

def get_college_dropdown_options():
    """
    Returns a sorted list of '(Code) College Name' for searchable selection.
    """
    options = []
    # Sort keys numerically where possible
    def sort_key(k):
        try:
            return (0, int(k))
        except ValueError:
            return (1, k)
            
    sorted_codes = sorted(college_master.college_master.keys(), key=sort_key)
    for code in sorted_codes:
        name = college_master.college_master[code].get('COLL_NAME', '').strip()
        if name and name.lower() != 'nan':
            options.append(f"{code} - {name}")
    return options
