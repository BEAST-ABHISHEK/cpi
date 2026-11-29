
# import requests

# CLIENT_ID = "sb-4713d0f5-79f4-4915-9c5a-ad4c417ab4c4!b83925|it-rt-myc-ies-inttech17-accenture-com!b16077"
# CLIENT_SECRET = "3ebf2af2-604a-4681-bd65-80221d4ec81f$KdcMi7kerxHiotEhwjEFg6c406oFVmtODVSC87DaQGI="
# TOKEN_URL = "https://myc-ies-inttech17-accenture-com.authentication.eu10.hana.ondemand.com/oauth/token"

# CPI_BASE_URL = "https://myc-ies-inttech17-accenture-com.integrationsuite.cfapps.eu10.hana.ondemand.com"


import requests
import json
import base64
import re
from getpass import getpass
from urllib.parse import urlparse


# ============================================================
# 1. CONFIGURATION
# ============================================================

CLIENT_ID = input("Enter OAuth Client ID: ").strip()
CLIENT_SECRET = getpass("Enter OAuth Client Secret: ")

TOKEN_URL = input("Enter OAuth Token URL: ").strip()
CPI_BASE_URL = input("Enter CPI Base URL: ").strip().rstrip("/")

API_URL = CPI_BASE_URL + "/api/v1/MessageProcessingLogs"

TIMEOUT = 30


# ============================================================
# 2. GENERATE OAUTH ACCESS TOKEN
# ============================================================

def generate_access_token():

    print("\n" + "=" * 60)
    print("STEP 1: GENERATING OAUTH ACCESS TOKEN")
    print("=" * 60)

    try:

        response = requests.post(
            TOKEN_URL,
            data={
                "grant_type": "client_credentials"
            },
            auth=(
                CLIENT_ID,
                CLIENT_SECRET
            ),
            headers={
                "Accept": "application/json"
            },
            timeout=TIMEOUT
        )

        print("Token HTTP Status:", response.status_code)
        print(
            "Token Content-Type:",
            response.headers.get("Content-Type")
        )

        if response.status_code != 200:

            print("Token generation failed.")
            print("Response:", response.text[:500])

            return None

        token_data = response.json()

        access_token = token_data.get("access_token")

        if not access_token:

            print("Access token missing in response.")
            return None

        print("Access token generated successfully.")

        print(
            "Token Type:",
            token_data.get("token_type", "Not provided")
        )

        print(
            "Expires In:",
            token_data.get("expires_in", "Not provided")
        )

        return access_token

    except requests.exceptions.RequestException as error:

        print("OAuth connection error:", error)
        return None

    except ValueError:

        print("Token endpoint did not return valid JSON.")
        return None


# ============================================================
# 3. DECODE TOKEN CLAIMS
# ============================================================

def inspect_token(access_token):

    print("\n" + "=" * 60)
    print("STEP 2: INSPECTING ACCESS TOKEN CLAIMS")
    print("=" * 60)

    parts = access_token.split(".")

    if len(parts) != 3:

        print("Token is not a standard three-part JWT.")
        print("Claims cannot be decoded using this method.")
        return

    try:

        payload = parts[1]

        payload += "=" * (-len(payload) % 4)

        decoded_payload = base64.urlsafe_b64decode(
            payload
        )

        claims = json.loads(decoded_payload)

        fields = [
            "iss",
            "aud",
            "client_id",
            "cid",
            "scope",
            "grant_type",
            "exp",
            "iat",
            "sub",
            "authorities"
        ]

        for field in fields:

            value = claims.get(
                field,
                "Not present"
            )

            print(f"{field}: {value}")

        print("\nToken claims decoded successfully.")

        print(
            "NOTE: Decoding claims does not verify "
            "the token signature."
        )

    except Exception as error:

        print("Unable to decode token claims:", error)


# ============================================================
# 4. CALL SAP CPI MONITORING API
# ============================================================

def test_monitoring_api(access_token):

    print("\n" + "=" * 60)
    print("STEP 3: CALLING SAP CPI MONITORING API")
    print("=" * 60)

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Accept": "application/json"
    }

    params = {
        "$top": "1",
        "$format": "json"
    }

    try:

        response = requests.get(
            API_URL,
            headers=headers,
            params=params,
            timeout=TIMEOUT,
            allow_redirects=False
        )

        print("API HTTP Status:", response.status_code)

        print("Requested URL:", API_URL)

        print("Response URL:", response.url)

        print(
            "Content-Type:",
            response.headers.get("Content-Type")
        )

        print(
            "Redirect Location:",
            response.headers.get("Location")
        )

        print(
            "WWW-Authenticate:",
            response.headers.get("WWW-Authenticate")
        )

        print(
            "Redirect History:",
            len(response.history)
        )

        content_type = response.headers.get(
            "Content-Type",
            ""
        ).lower()

        # ----------------------------------------
        # JSON RESPONSE
        # ----------------------------------------

        if "json" in content_type:

            print("\nSAP returned JSON.")

            try:

                data = response.json()

                print(
                    json.dumps(
                        data,
                        indent=4
                    )[:2000]
                )

                results = (
                    data.get("d", {})
                    .get("results", [])
                )

                print(
                    "\nRecords returned:",
                    len(results)
                )

                if response.status_code == 200:

                    print(
                        "\nSUCCESS: Monitoring API "
                        "returned HTTP 200 with JSON."
                    )

                else:

                    print(
                        "\nAPI returned JSON but HTTP "
                        "status is not 200."
                    )

            except ValueError:

                print("Response declared JSON but parsing failed.")
                print(response.text[:500])

        # ----------------------------------------
        # HTML RESPONSE
        # ----------------------------------------

        elif "html" in content_type:

            print("\nWARNING: SAP returned HTML.")

            html = response.text

            print(
                "HTML response length:",
                len(html)
            )

            print(
                "Contains Identity Provider text:",
                "identity provider" in html.lower()
            )

            # Extract JavaScript authentication destination.
            match = re.search(
                r'location\s*=\s*["\'](https?://[^"\']+)',
                html,
                re.IGNORECASE
            )

            if match:

                destination = match.group(1)

                parsed = urlparse(destination)

                print(
                    "Authentication destination host:",
                    parsed.hostname
                )

            else:

                print(
                    "No JavaScript authentication "
                    "destination detected."
                )

            print("\nHTML preview:")
            print(html[:500])

            print(
                "\nDIAGNOSIS: The API request received "
                "an HTML login response instead of JSON."
            )

        else:

            print("\nUnexpected response content type.")

            print("Response preview:")
            print(response.text[:500])

        return response

    except requests.exceptions.RequestException as error:

        print("Monitoring API connection error:", error)
        return None


# ============================================================
# 5. MAIN EXECUTION
# ============================================================

def main():

    print("\nSAP CPI OAUTH MONITORING DIAGNOSTIC")
    print("=" * 60)

    access_token = generate_access_token()

    if not access_token:

        print("\nStopping: OAuth token generation failed.")
        return

    inspect_token(access_token)

    response = test_monitoring_api(access_token)

    print("\n" + "=" * 60)
    print("DIAGNOSTIC COMPLETED")
    print("=" * 60)

    if response is not None:

        print(
            "Final API HTTP Status:",
            response.status_code
        )

    print(
        "\nDo not share your access token, "
        "client secret, or authentication cookies."
    )


if __name__ == "__main__":
    main()
