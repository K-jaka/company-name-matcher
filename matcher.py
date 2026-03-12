import pandas as pd
import re
from rapidfuzz import process, fuzz


def our_data():
    # NOTE: Replace __placeholder__ with your own Excel file path.
    # The actual filename is omitted to protect proprietary data.
    df_our_data = pd.read_excel(r"__placeholder__", sheet_name='Export')
    return df_our_data


def name_loop(df_our_data):
    # Build name lists 
    # Extract all partner names and make a lowercase copy for case-insensitive matching
    our_names = df_our_data['Partner Name'].dropna().astype(str).tolist()
    lower_our_names = [name.lower() for name in our_names]

    # Add a lowercase column so we can quickly look up rows by matched name later
    df_our_data['_lower_partner_name'] = df_our_data['Partner Name'].str.lower()

    # Get the incoming account names — strip whitespace, drop blanks and duplicates
    their_names = (
        df_our_data['Account Name']
        .dropna()
        .astype(str)
        .str.strip()
    )
    their_names = their_names[their_names != ""].drop_duplicates().tolist()

    # Pre-build formatted address column
    # Combine address parts into one string per partner row (done once, not inside the loop)
    # Format: "Street\nPostcode City\nCountry"
    df_our_data['Formatted_address'] = (
        df_our_data['Partner Address'].fillna('') + '\n' +
        df_our_data['Partner Post Code'].fillna('').astype(str).str.replace(r'\.0$', '', regex=True) + ' ' +
        df_our_data['Partner City'].fillna('').str.title() + '\n' +
        df_our_data['Partner Country Code'].fillna('')
    )

    best_matches = []

    # Loop through every incoming account name
    for idx1, name1 in enumerate(their_names):
        # Print progress every 200 names so you know it's still running
        if idx1 % 200 == 0:
            print(f"Processing {idx1} / {len(their_names)} names...")

        name1_lower = name1.lower()

        # Find the closest matching partner name using fuzzy token sort ratio
        # token_sort_ratio sorts words alphabetically before comparing,
        # so "Kranjc Jaka" and "Jaka Kranjc" would score 100
        best_match = process.extractOne(name1_lower, choices=lower_our_names, scorer=fuzz.token_sort_ratio)

        # Look up the full row(s) for this account name to get their address info
        matching_rows = df_our_data[df_our_data['Account Name'].str.strip() == name1]

        # Extract "their" side address details
        if matching_rows.empty:
            # No matching row found — set all their fields to empty/None
            their_code = None
            their_addy = ''
            their_city = ''
            their_postcode = None
            channel = ''
            sub_channel = ''
        else:
            their_row = matching_rows.iloc[0]
            their_code = their_row.get('External ID')
            their_addy = str(their_row.get('Address 1', ''))
            their_city = their_row.get('Address 1: City', '')
            # Extract 4-digit postcode from the address string using regex
            postcode_match = re.search(r'\b\d{4}\b', their_addy)
            their_postcode = postcode_match.group(0) if postcode_match else None
            channel = their_row.get('Channel', '')
            sub_channel = their_row.get('Sub Channel', '')

        # Extract "our" side details and score the address 
        if best_match:
            best_match_name, score, _ = best_match

            # Look up our matched partner row by the lowercase name
            matched_idx = df_our_data[df_our_data['_lower_partner_name'] == best_match_name].index

            if not matched_idx.empty:
                matched_row = df_our_data.loc[matched_idx[0]]
                our_code = matched_row.get('Partner Code')
                formatted_address = matched_row['Formatted_address']
                our_addy = matched_row.get('Partner Address')
                our_postcode = matched_row.get('Partner Post Code')
                our_city = matched_row.get('Partner City')
                our_countrycode = matched_row.get('Partner Country Code')
            else:
                # Matched name found but no corresponding row — set to None
                our_code = formatted_address = our_addy = our_postcode = our_city = our_countrycode = None

            # Secondary check: score address similarity to validate the name match
            # Only runs if both addresses exist and name score is valid
            address_score = 0
            if score < 101 and their_addy and formatted_address:
                address_score = fuzz.token_sort_ratio(their_addy.lower(), formatted_address.lower())

            best_matches.append((
                name1, their_code, their_addy, their_postcode, their_city,
                best_match_name, our_code, formatted_address, our_addy,
                our_postcode, our_city, our_countrycode, channel, sub_channel,
                score, address_score
            ))
        else:
            # No fuzzy match found at all — append zeros for both scores
            best_matches.append((
                name1, their_code, their_addy, their_postcode, their_city,
                None, None, None, None, None, None, None, None, None,
                0, 0
            ))

    # Build results DataFrame 
    results_df = pd.DataFrame(best_matches, columns=[
        'their name', 'their code', 'their address', 'their postcode',
        'their city', 'our matched name', 'our code', 'formatted_address',
        'our address', 'our postcode', 'our city', 'our country code',
        'Channel', 'Sub Channel', 'Match_Percentage', 'Match_Address_Score'
    ])

    # Flag rows where BOTH name and address score above 95 — high confidence match
    results_df['95+ Confirmed_Match'] = (
        (results_df['Match_Percentage'] > 95) &
        (results_df['Match_Address_Score'] > 95)
    ).astype(int)

    # Flag rows where the combined score exceeds 175 — near-matches
    results_df['175+ Combined'] = (
        (results_df['Match_Percentage'] + results_df['Match_Address_Score']) > 175
    ).astype(int)

    # Keep only the useful output columns and sort by best name match first
    results_df = results_df[[
        'their name', 'their address', 'their city', 'our matched name',
        'formatted_address', 'our city', 'our code', 'Channel', 'Sub Channel',
        'Match_Percentage', 'Match_Address_Score', '95+ Confirmed_Match', '175+ Combined'
    ]].sort_values(by='Match_Percentage', ascending=False)

    return results_df


def main():
    df_our_data = our_data()
    print("Data loaded.")
    results_df = name_loop(df_our_data)
    print("Matching completed.")
    return results_df


def save_results(results_df):
    # Write results to Excel — index=False keeps row numbers out of the file
    results_df.to_excel(r'GitHub.xlsx', index=False)
    print("Results saved to GitHub.xlsx")


if __name__ == "__main__":
    results_df = main()
    save_results(results_df)