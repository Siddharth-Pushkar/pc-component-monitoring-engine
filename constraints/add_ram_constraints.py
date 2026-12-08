import re

def add_ddr_match(model, mobo_df, mobo_vars, ram_df, ram_vars):
    mobo_by, ram_by = {"DDR4": [], "DDR5": []}, {"DDR4": [], "DDR5": []}
    for m in range(len(mobo_df)):
        t = str(mobo_df.loc[m, "Memory Type"]).upper()
        for d in mobo_by:
            if d in t:
                mobo_by[d].append(m)
    for r in range(len(ram_df)):
        s = str(ram_df.loc[r].get("Speed", ram_df.loc[r, "Name"])).upper()
        d = re.search(r"DDR\d", s)
        if d and d.group() in ram_by:
            ram_by[d.group()].append(r)
    for d in ("DDR4", "DDR5"):
        model.Add(sum(mobo_vars[m] for m in mobo_by[d]) ==
                  sum(ram_vars[r] for r in ram_by[d]))