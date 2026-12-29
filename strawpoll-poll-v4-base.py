import requests
from datetime import datetime, timezone, timedelta

API_V3 = "https://api.strawpoll.com/v3"
API_V4 = "https://strawpoll.com/api/v4"

# Change these keys as per your account
API_KEY_V3 = "155c5578-767b-11f0-8992-d26468717338"
API_KEY_V4 = "sp_qOzu0lWXBOJ9DMJiW20Gu-1HAAB4zJuZ"

options = [
    # "Qorma",
    "Daal Maash"
]

# Unix Time Conversion, with default parameters
def unix_time(year=2026, month=12, day=2, hour=11, minutes=30, seconds=0):
    tz = timezone(timedelta(hours=5))
    dt = datetime(year, month, day, hour, minutes, seconds, tzinfo=tz)
    if len(options) == 1:
        return int(dt.timestamp()) # follows the v3 base URL
    else:
        return dt # follows the v4 base URL


# Add lunch options here
options = [
    # "Qorma",
    "Daal Maash"
]

# Select API version based on the number of options
if len(options) == 1:
    endpoint = API_V3
    api_key = API_KEY_V3

    poll_options = [
        {
            "type": "text",
            "value": option
        }
        for option in options
    ]

    payload = {
        "title": "Lunch Menu",
        "media": None,
        "poll_options": poll_options,
        "poll_config": {
            "is_private": False,
            "vote_type": "default",
            "allow_comments": True,
            "allow_indeterminate": False,
            "allow_other_option": False,
            "custom_design_colors": None,
            "deadline_at": unix_time(day=4), # Replace as needed here
            "duplication_checking": "session",
            "allow_vpn_users": False,
            "edit_vote_permissions": "admin_voter",
            "force_appearance": "auto",
            "hide_participants": False,
            "is_multiple_choice": False,
            "multiple_choice_min": None,
            "multiple_choice_max": None,
            "number_of_winners": 1,
            "randomize_options": False,
            "require_voter_names": True,
            "results_visibility": "always",
            "use_custom_design": False
        },
        "poll_meta": {
            "description": None,
            "location": None
        },
        "type": "multiple_choice"
    }

else:
    endpoint = API_V4
    api_key = API_KEY_V4

    payload = {
        "title": "Lunch Menu",
        "options": options,
        "type": "multiple_choice",
        "allowMultiple": False,
        "allowOther": False,
        "requireNames": True,
        "resultsVisibility": "public",
        "duplicateCheck": "session",
        "closesAt": unix_time(day=4).isoformat()
    }


response = requests.post(
    endpoint + "/polls",
    json=payload,
    headers={
        "X-API-Key": api_key,
        "Content-Type": "application/json"
    }
)

if response.status_code in (200, 201):
    poll = response.json()

    if len(options) == 1:
        print(poll["url"])
    else:
        print(poll["urls"]["voteUrl"])

else:
    print("Failed to create poll")
    print("Status:", response.status_code)
    print("Error:", response.text)