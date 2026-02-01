import statbotics
import tbapy
import json
import os
import sys
import getopt
import xlsxwriter
from statistics import mean, quantiles

def team_key_to_numeral(team_key):
    """ Returns a string cleansed for internal dict key storage """
    return team_key[3:]

def get_sorted_qual_matches(match_keys):
    temp_keys = []
    for match_key in match_keys:
        if match_key["comp_level"] == "qm":
            temp_keys.append(match_key)
    return sorted(temp_keys, key=lambda item: int(item["key"].split("_qm")[1]))

if __name__ == "__main__":

    # Command line arguments

    verbose = True
    debug = True

    args = sys.argv[1:]
    options = "vd"
    long_options = ["verbose", "debug"]

    try:
        arguments, values = getopt.getopt(args, options, long_options)
        for currentArg, currentVal in arguments:
            if currentArg in ("-v", "--verbose"):
                if currentVal == "True":
                    verbose = True
                else:
                    verbose = False
            elif currentArg in ("-d", "--debug"):
                if currentVal == "True":
                    debug = True
                else:
                    debug = False
    except getopt.error as err:
        print(str(err))

    # Filenames

    tba_key_filename = "tba_key.txt"
    json_filename = "event_epa_saved_data.json"

    # Access TBA

    if tba_key_filename in os.listdir():
        with open(tba_key_filename, 'r') as read_file:
            tba_key = read_file.read()
            print("Using TBA key found in tba_key.txt")
    else:
        tba_key = input("TBA Key?\n")
    tba = tbapy.TBA(tba_key)

    # Identify event data source

    event_code = input("Which event?\n")
    if json_filename not in os.listdir():
        with open(json_filename, 'w') as write_file:
            write_file.write("{}")
    with open(json_filename, mode="r", encoding="utf-8") as read_file:
        saved_data = json.load(read_file)
    pull_data = False
    if event_code in saved_data.keys():
        response = input("Event data already stored locally. Refresh and recalculate? Y/N\n")
        if response.lower() == "y":
            pull_data = True
    else:
        pull_data = True
    
    # Load data, remotely or locally
    
    sb = statbotics.Statbotics()
    if pull_data:
        if verbose or debug:
            print("Pulling data...")
        event_teams = tba.event_teams(event_code)
        team_numbers = []
        for team in event_teams:
            team_key = team["key"]
            team_number = int(team_key[3:])
            team_numbers.append(team_number)
        team_numbers.sort()
        event_year = tba.event(event_code)["year"]
        
        # First pass: Calculate mean and 10th percentile of past three years

        team_epas = {}
        year_1_epas = []
        year_2_epas = []
        year_3_epas = []
        for team_number in team_numbers:
            if verbose or debug:
                print(team_number)

            try:
                epa_recent_1 = sb.get_team_year(team_number, event_year - 1)["epa"]["total_points"]["mean"]
                year_1_epas.append(epa_recent_1)
            except UserWarning:
                if debug:
                    print("No data found: Year 1")
            try:
                epa_recent_2 = sb.get_team_year(team_number, event_year - 2)["epa"]["total_points"]["mean"]
                year_2_epas.append(epa_recent_2)
            except UserWarning:
                if debug:
                    print("No data found: Year 2")
            try:
                epa_recent_3 = sb.get_team_year(team_number, event_year - 3)["epa"]["total_points"]["mean"]
                year_3_epas.append(epa_recent_3)
            except UserWarning:
                if debug:
                    print("No data found: Year 3")

        year_1_mean = mean(year_1_epas)
        year_1_10th_percentile = quantiles(year_1_epas, n=10)[0]
        year_2_mean = mean(year_2_epas)
        year_2_10th_percentile = quantiles(year_2_epas, n=10)[0]
        year_3_mean = mean(year_3_epas)
        year_3_10th_percentile = quantiles(year_3_epas, n=10)[0]

        if verbose or debug:
            print("Year 1 Mean:\t\t" + str(year_1_mean))
            print("Year 2 Mean:\t\t" + str(year_2_mean))
            print("Year 3 Mean:\t\t" + str(year_3_mean))
            print("Year 1 10th Percentile:\t" + str(year_1_10th_percentile))
            print("Year 2 10th Percentile:\t" + str(year_2_10th_percentile))
            print("Year 3 10th Percentile:\t" + str(year_3_10th_percentile))

        # Second pass: Calculate and add to dict
        
        recent_epa_summaries = []
        for team_number in team_numbers:
            if verbose or debug:
                print(team_number)

            try:
                epa_recent_1 = sb.get_team_year(team_number, event_year - 1)["epa"]["total_points"]["mean"]
                epa_recent_1 = epa_recent_1 / year_1_10th_percentile
            except UserWarning:
                epa_recent_1 = 0.0
            try:
                epa_recent_2 = sb.get_team_year(team_number, event_year - 2)["epa"]["total_points"]["mean"]
                epa_recent_2 = epa_recent_2 / year_2_10th_percentile
            except UserWarning:
                epa_recent_2 = 0.0
            try:
                epa_recent_3 = sb.get_team_year(team_number, event_year - 3)["epa"]["total_points"]["mean"]
                epa_recent_3 = epa_recent_3 / year_3_10th_percentile
            except UserWarning:
                epa_recent_3 = 0.0

            
            # Create recent performance weighting

            if epa_recent_1 == 0:
                epa_recent_weighted = 1.0 # Mean
            elif epa_recent_2 == 0:
                epa_recent_weighted = epa_recent_1
            elif epa_recent_3 == 0:
                epa_recent_weighted = 0.67 * epa_recent_1 + 0.33 * epa_recent_2
            else:
                epa_recent_weighted = 0.5 * epa_recent_1 + 0.333 * epa_recent_2 + 0.167 * epa_recent_3
            recent_epa_summaries.append(epa_recent_weighted)

            # Create dict

            recent_epas = {
                "recent_weighted_average": round(epa_recent_weighted, 2),
                str(event_year - 1): round(epa_recent_1, 2),
                str(event_year - 2): round(epa_recent_2, 2),
                str(event_year - 3): round(epa_recent_3, 2)
            }
            team_epas[str(team_number)] = recent_epas

        epa_summary_mean = mean(recent_epa_summaries)
        epa_summary_10th_percentile = quantiles(recent_epa_summaries, n=10)[0]

        for team_number in team_numbers:
            if verbose or debug:
                print(team_number)

        if verbose or debug:
            print("Storing locally...")
        saved_data[event_code] = team_epas
        with open(json_filename, mode="w", encoding="utf-8") as write_file:
            json.dump(saved_data, write_file, indent=4)
        if verbose or debug:
            print("Data pulled and stored locally")
    else:
        if verbose or debug:
            print("Using local data")
        team_epas = saved_data[event_code]
        event_year = int(event_code[0:4])
        recent_epa_summaries = []
        for epas in team_epas.values():
            recent_epa_summaries.append(epas["recent_weighted_average"])
        epa_summary_mean = mean(recent_epa_summaries)
        epa_summary_10th_percentile = quantiles(recent_epa_summaries, n=10)[0]

    if debug:
        print("\n\n-------------------------------------------------------------\n\n")
        print("Team EPAs")
        print(team_epas)

    sorted_team_epas = dict(sorted(team_epas.items(), 
                          key=lambda item: item[1]["recent_weighted_average"], reverse=True))
    if debug:
        print("\n\n-------------------------------------------------------------\n\n")
        print("Sorted Team EPAs")
        print(sorted_team_epas)

    # Strength of schedule calculation

    run_sos = False
    response = input("Determine strength of schedule for a team? Y/N\n")
    schedule_data = []
    if response.lower() == "y":
        target_team_number = int(input("Which team number?\n"))
        print("Pulling data...")
        match_keys = tba.team_matches(target_team_number, event_code, "simple")
        print("Data pulled")

        if verbose or debug:
            print("Calculating schedule data...")

        expected_wins = 0
        expected_losses = 0
        expected_ties = 0
        average_team_expected_wins = 0
        average_team_expected_losses = 0
        average_team_expected_ties = 0

        match_keys = get_sorted_qual_matches(match_keys)
        for match_key in match_keys:
            if debug:
                print()
                print("Match Key:")
                print(match_key["key"])
            red_team_keys_raw = match_key["alliances"]["red"]["team_keys"]
            blue_team_keys_raw  = match_key["alliances"]["blue"]["team_keys"]

            red_team_keys = []
            for team_key in red_team_keys_raw:
                red_team_keys.append(team_key_to_numeral(team_key))
            blue_team_keys = []
            for team_key in blue_team_keys_raw:
                blue_team_keys.append(team_key_to_numeral(team_key))

            if debug:
                print("Red Team Keys")
                print(red_team_keys)
                print("Blue Team Keys")
                print(blue_team_keys)
                print()
            team_alliance = ""
            if str(target_team_number) in red_team_keys:
                team_alliance = "Red"
                team_position = "Red " + str(red_team_keys.index(str(target_team_number)) + 1)
            else:
                team_alliance = "Blue"
                team_position = "Blue " + str(blue_team_keys.index(str(target_team_number)) + 1)

            red_team_1_summary = sorted_team_epas[red_team_keys[0]]["recent_weighted_average"]
            red_team_2_summary = sorted_team_epas[red_team_keys[1]]["recent_weighted_average"]
            red_team_3_summary = sorted_team_epas[red_team_keys[2]]["recent_weighted_average"]
            blue_team_1_summary = sorted_team_epas[blue_team_keys[0]]["recent_weighted_average"]
            blue_team_2_summary = sorted_team_epas[blue_team_keys[1]]["recent_weighted_average"]
            blue_team_3_summary = sorted_team_epas[blue_team_keys[2]]["recent_weighted_average"]

            # modifier = 0.0 #3.0 * epa_summary_10th_percentile
            red_alliance_summary = red_team_1_summary * red_team_2_summary * red_team_3_summary # - modifier
            blue_alliance_summary = blue_team_1_summary * blue_team_2_summary * blue_team_3_summary # - modifier
            
            # Calculations (direct)

            favored_alliance = ""
            favored_percent = 0.0
            total_summary_normalized = red_alliance_summary + blue_alliance_summary
            if red_alliance_summary > blue_alliance_summary:
                favored_alliance = "Red"
                favored_percent = round((100.0 * red_alliance_summary / total_summary_normalized), 1)
            elif red_alliance_summary < blue_alliance_summary:
                favored_alliance = "Blue"
                favored_percent = round((100.0 * blue_alliance_summary / total_summary_normalized), 1)
            else:
                favored_alliance = "Even"

            if team_alliance == favored_alliance:
                team_favored = "Yes"
                expected_wins += 1
            elif favored_alliance == "Even":
                team_favored = "Draw"
                expected_ties += 1
            else:
                team_favored = "No"
                expected_losses += 1
            
            # Calculations (substituting an event-average team)

            target_team_summary = sorted_team_epas[str(target_team_number)]["recent_weighted_average"]
            average_team_replacement_red_summary = red_alliance_summary
            average_team_replacement_blue_summary = blue_alliance_summary
            if team_alliance == "Red":
                average_team_replacement_red_summary /= target_team_summary
                average_team_replacement_red_summary *= epa_summary_mean
            if team_alliance == "Blue":
                average_team_replacement_blue_summary /= target_team_summary
                average_team_replacement_blue_summary *= epa_summary_mean
            
            average_team_favored_alliance = ""
            if red_alliance_summary > blue_alliance_summary:
                average_team_favored_alliance = "Red"
            elif red_alliance_summary < blue_alliance_summary:
                average_team_favored_alliance = "Blue"
            else:
                average_team_favored_alliance = "Even"

            if team_alliance == average_team_favored_alliance:
                average_team_favored = "Yes"
                average_team_expected_wins += 1
            elif average_team_favored_alliance == "Even":
                average_team_favored = "Draw"
                average_team_expected_ties += 1
            else:
                average_team_favored = "No"
                average_team_expected_losses += 1

            # Logging

            match_generated_data = {
                "Match": int(match_key["key"].split("_qm")[1]),
                "Red 1": red_team_keys[0],
                "Red 2": red_team_keys[1],
                "Red 3": red_team_keys[2],
                "Blue 1": blue_team_keys[0],
                "Blue 2": blue_team_keys[1],
                "Blue 3": blue_team_keys[2],
                "Red 1 Summary EPA": red_team_1_summary,
                "Red 2 Summary EPA": red_team_2_summary,
                "Red 3 Summary EPA": red_team_3_summary,
                "Blue 1 Summary EPA": blue_team_1_summary,
                "Blue 2 Summary EPA": blue_team_2_summary,
                "Blue 3 Summary EPA": blue_team_3_summary,
                "Favored Alliance": favored_alliance,
                "Percent Favored": favored_percent,
                str(target_team_number) + " Favored?": team_favored,
                "Average Team Favored?": average_team_favored,
                str(target_team_number) + " Alliance": team_alliance,
                str(target_team_number) + " Position": team_position,
            }
            schedule_data.append(match_generated_data)
        if verbose or debug:
            print("Schedule data calculated")
        if debug:
            print(schedule_data)

    # Store in .xlxs

    if debug:
        print("Opening .xlxs")
    
    workbook_filename = event_code + "_prescout.xlxs"
    workbook = xlsxwriter.Workbook(workbook_filename)
    worksheet = workbook.add_worksheet("Cover")

    bold = workbook.add_format({"bold": True})
    light_red_format = workbook.add_format({"bg_color": "#ea9999"})
    bright_red_format = workbook.add_format({"bg_color": "#ff0000",
                                             "font_color": "#ffffff",
                                             "bold": True})
    light_blue_format = workbook.add_format({"bg_color": "#9fc5e8"})
    bright_blue_format = workbook.add_format({"bg_color": "#0000ff",
                                             "font_color": "#ffffff",
                                             "bold": True})
    bright_yellow_format = workbook.add_format({"bg_color": "#ffff00"})
    gray_format = workbook.add_format({"bg_color": "#999999"})
    bright_green_format = workbook.add_format({"bg_color": "#00ff00",
                                               "bold": True})

    if debug:
        print("Writing To Worksheet: Cover")

    worksheet.write("A1", "Expected Points Added Prescout", bold)
    worksheet.write("A2", "Populated Via Script By:", bold)
    worksheet.write("B2", "Cate Sullivan - FRC 3944 - 2026")
    worksheet.write("A3", "Event Data Powered By:", bold)
    worksheet.write("B3", "thebluealliance.com")
    worksheet.write("A4", "EPAs Calculated and Served By:", bold)
    worksheet.write("B4", "statbotics.io")

    worksheet.set_column("A:A", 30)
    worksheet.set_column("B:B", 30)

    if debug:
        print("Writing To Worksheet: EPA Table")
    
    worksheet = workbook.add_worksheet("EPA Table")
    
    worksheet.set_column("A:A", 12)
    worksheet.set_column("B:B", 12)
    worksheet.set_column("C:C", 12)
    worksheet.set_column("D:D", 12)
    worksheet.set_column("E:E", 12)

    worksheet.write("A1", "Team", bold)
    worksheet.write("B1", "Summary", bold)
    worksheet.write("C1", event_year - 1, bold)
    worksheet.write("D1", event_year - 2, bold)
    worksheet.write("E1", event_year - 3, bold)

    row = 1
    for team_number, team_data in zip(sorted_team_epas.keys(), sorted_team_epas.values()):
        worksheet.write(row, 0, int(team_number), bold)
        worksheet.write(row, 1, int(team_data["recent_weighted_average"]))
        worksheet.write(row, 2, int(team_data[str(event_year - 1)]))
        worksheet.write(row, 3, int(team_data[str(event_year - 2)]))
        worksheet.write(row, 4, int(team_data[str(event_year - 3)]))
        row += 1

    if debug:
        print("Writing To Worksheet: " + str(target_team_number) + " Match Previews")
    
    worksheet = workbook.add_worksheet("Match Previews")

    worksheet.set_column("A:A", 12)
    worksheet.set_column("B:B", 12)
    worksheet.set_column("C:C", 12)
    worksheet.set_column("D:D", 12)
    worksheet.set_column("E:E", 12)
    worksheet.set_column("E:E", 12)
    worksheet.set_column("F:F", 12)
    worksheet.set_column("G:G", 12)
    worksheet.set_column("H:H", 12)
    worksheet.set_column("I:I", 16)
    worksheet.set_column("J:J", 22)
    worksheet.set_column("K:K", 22)
    worksheet.set_column("L:L", 6)
    worksheet.set_column("M:M", 12)
    worksheet.set_column("N:N", 12)
    worksheet.set_column("O:O", 12)
    worksheet.set_column("P:P", 6)
    worksheet.set_column("Q:P", 22)
    worksheet.set_column("R:P", 22)
    worksheet.set_column("S:P", 22)
    worksheet.set_column("T:T", 6)
    worksheet.set_column("U:U", 22)

    worksheet.write("A1", "Match", bold)
    worksheet.write("B1", "Red 1", bold)
    worksheet.write("C1", "Red 2", bold)
    worksheet.write("D1", "Red 3", bold)
    worksheet.write("E1", "Blue 1", bold)
    worksheet.write("F1", "Blue 2", bold)
    worksheet.write("G1", "Blue 3", bold)
    worksheet.write("H1", "Favored", bold)
    worksheet.write("I1", "Percent Favored", bold)
    worksheet.write("J1", str(target_team_number) + " Favored?", bold)
    worksheet.write("K1", "Average Team Favored?", bold)

    worksheet.write("M1", "Expected Wins", bold)
    worksheet.write("N1", "Expected Losses", bold)
    worksheet.write("O1", "Expected Ties", bold)
    worksheet.write("Q1", "Average Team Expected Losses", bold)
    worksheet.write("R1", "Average Team Expected Losses", bold)
    worksheet.write("S1", "Average Team Expected Ties", bold)
    worksheet.write("V1", "Average Team Summary EPA", bold)

    row = 1
    for match_data in schedule_data:

        # Write data

        if match_data["Favored Alliance"] == "Red":
            favored_format = bright_red_format
        elif match_data["Favored Alliance"] == "Blue":
            favored_format = bright_blue_format
        else:
            favored_format = gray_format
        
        if match_data[str(target_team_number) + " Favored?"] == "Yes":
            target_favored_format = bright_green_format
        elif match_data[str(target_team_number) + " Favored?"] == "No":
            target_favored_format = bright_red_format
        else:
            target_favored_format = gray_format
        
        if match_data["Average Team Favored?"] == "Yes":
            average_favored_format = bright_green_format
        elif match_data["Average Team Favored?"] == "No":
            average_favored_format = bright_red_format
        else:
            average_favored_format = gray_format

        team_formats = {
            "Red 1": light_red_format,
            "Red 2": light_red_format,
            "Red 3": light_red_format,
            "Blue 1": light_blue_format,
            "Blue 2": light_blue_format,
            "Blue 3": light_blue_format,
            }
        team_formats[match_data[str(target_team_number) + " Position"]] = bright_yellow_format

        worksheet.write(row, 0, match_data["Match"], bold)
        worksheet.write(row, 1, int(match_data["Red 1"]), team_formats["Red 1"])
        worksheet.write(row, 2, int(match_data["Red 2"]), team_formats["Red 2"])
        worksheet.write(row, 3, int(match_data["Red 3"]), team_formats["Red 3"])
        worksheet.write(row, 4, int(match_data["Blue 1"]), team_formats["Blue 1"])
        worksheet.write(row, 5, int(match_data["Blue 2"]), team_formats["Blue 2"])
        worksheet.write(row, 6, int(match_data["Blue 3"]), team_formats["Blue 3"])
        worksheet.write(row, 7, match_data["Favored Alliance"], favored_format)
        worksheet.write(row, 8, str(match_data["Percent Favored"]) + "%", favored_format)
        worksheet.write(row, 9, match_data[str(target_team_number) + " Favored?"], target_favored_format)
        worksheet.write(row, 10, match_data["Average Team Favored?"], average_favored_format)

        row += 1
        worksheet.write(row, 0, "EPA Summary", bold)
        worksheet.write(row, 1, match_data["Red 1 Summary EPA"], team_formats["Red 1"])
        worksheet.write(row, 2, match_data["Red 2 Summary EPA"], team_formats["Red 2"])
        worksheet.write(row, 3, match_data["Red 3 Summary EPA"], team_formats["Red 3"])
        worksheet.write(row, 4, match_data["Blue 1 Summary EPA"], team_formats["Blue 1"])
        worksheet.write(row, 5, match_data["Blue 2 Summary EPA"], team_formats["Blue 2"])
        worksheet.write(row, 6, match_data["Blue 3 Summary EPA"], team_formats["Blue 3"])
        row += 2
    
    worksheet.write("M2", expected_wins)
    worksheet.write("N2", expected_losses)
    worksheet.write("O2", expected_ties)
    worksheet.write("Q2", average_team_expected_wins)
    worksheet.write("R2", average_team_expected_losses)
    worksheet.write("S2", average_team_expected_ties)
    worksheet.write("V2", epa_summary_mean)

    worksheet.freeze_panes(0, 1)
    worksheet.freeze_panes(1, 0)
    
    workbook.close()

    print("Data printed to: " + workbook_filename)
