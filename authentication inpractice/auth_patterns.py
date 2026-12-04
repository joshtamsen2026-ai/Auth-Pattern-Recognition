"""Part 2 - Code Implementation (auth_patterns.py)

Demonstrates:
1. Unauthenticated request to https://api.github.com/user (expect 401)
2. Unauthenticated request to https://api.github.com/users/octocat
   (expect 200)
3. create_auth_headers() builds headers for "bearer" or "api-key"
4. export_results_docx() writes all results to a .docx report with a
   short summary at the end, then opens it.
"""

# Standard library: os opens the report; urllib makes HTTP requests
# (HTTPError lets us read a 401 code without crashing).
import requests
import importlib
import os
from urllib.error import HTTPError
from urllib.request import urlopen

# Load python-docx without a direct module import so missing dependencies
# can be reported clearly by the runtime instead of at module load.
try:
    Document = importlib.import_module("docx").Document
except ImportError as exc:
    raise ImportError(
        "python-docx is required to export the report; install it with "
        "'pip install python-docx'."
    ) from exc


def get_status_code(url):
    """Return the HTTP status code, treating 4xx/5xx as data, not errors."""
    try:
        # `with` auto-closes the connection; timeout stops infinite hangs
        with urlopen(url, timeout=10) as response:
            # Success (2xx/3xx) - return the code
            return response.status
    except HTTPError as error:
        # Failure (e.g. 401) - return the code too; it is the data we want
        return error.code


def create_auth_headers(api_key, auth_type):
    """Build auth headers - credentials go in headers, never in URLs."""
    # .lower() accepts "Bearer"/"BEARER" - defends against caller typos
    if auth_type.lower() == "bearer":
        # Bearer scheme (OAuth2/JWT) - used by GitHub, OpenAI, modern APIs
        return {"Authorization": f"Bearer {api_key}"}

    if auth_type.lower() == "api-key":
        # API-key scheme - simpler custom header used by many SaaS APIs
        return {"X-API-Key": api_key}

    # Fail fast on an unknown scheme instead of silently returning None
    raise ValueError("auth_type must be 'bearer' or 'api-key'")


def test_github_endpoints():
    """Compare a protected vs. public endpoint; return results for report."""
    results = []

    # Protected endpoint: no credentials sent, so expect 401
    url = "https://api.github.com/user"
    status_code = get_status_code(url)
    print(f"/user status code: {status_code}")
    results.append((url, status_code, "Protected - expected 401"))

    # Public profile: anyone can view, so expect 200
    url = "https://api.github.com/users/octocat"
    status_code = get_status_code(url)
    print(f"/users/octocat status code: {status_code}")
    results.append((url, status_code, "Public - expected 200"))

    return results


def export_results_docx(endpoint_results, header_examples):
    """Write all results to auth_results.docx, add a summary, open it."""
    document = Document()
    document.add_heading("Authentication Patterns - Results", level=0)

    # Results section mirrors the console output line for line
    document.add_heading("Results", level=1)
    for url, code, _ in endpoint_results:
        # Show just the endpoint path (e.g. /user), like the console does
        path_only = url.replace("https://api.github.com", "")
        document.add_paragraph(f"{path_only} status code: {code}")

    document.add_paragraph("")
    document.add_paragraph("Header Examples:")
    for scheme, headers in header_examples:
        document.add_paragraph(f"{scheme} headers: {headers}")

    # Section 3: small summary at the end, as required
    document.add_heading("Summary", level=1)
    codes = [code for _, code, _ in endpoint_results]
    document.add_paragraph(
        f"The protected endpoint returned {codes[0]} because no "
        f"credentials were sent, while the public endpoint returned "
        f"{codes[1]} since it needs no authentication. "
        "create_auth_headers() produced valid Bearer and API-key "
        "headers - credentials always travel in headers, never URLs."
    )

    # Save next to this script, then open the report in Word
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "auth_results.docx")
    document.save(path)
    print(f"\nReport saved and opened: {path}")
    os.startfile(path)
    return path


# Only runs when executed directly, so imports don't trigger network calls
if __name__ == "__main__":
    endpoint_results = test_github_endpoints()

    print("\nHeader Examples:")

    # Fake token - real credentials belong in environment variables
    bearer_headers = create_auth_headers("example_token", "bearer")
    print("Bearer headers:", bearer_headers)

    # Same call, different scheme, to compare the two header formats
    api_key_headers = create_auth_headers("example_api_key", "api-key")
    print("API Key headers:", api_key_headers)

    # Write every result to a separate .docx report and open it
    export_results_docx(
        endpoint_results,
        [("Bearer", bearer_headers), ("API Key", api_key_headers)],
    )
