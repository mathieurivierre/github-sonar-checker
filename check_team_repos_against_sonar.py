#!/usr/bin/env python3

import argparse
import base64
import json
import logging
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import Dict
from typing import Iterable
from typing import List
from typing import Optional
from typing import Sequence
from typing import Tuple


DEFAULT_GITHUB_API_URL = "https://api.github.com"
DEFAULT_GITHUB_PAGE_SIZE = 100
DEFAULT_SONAR_PAGE_SIZE = 500
DEFAULT_ENV_PATH = ".env"
DEFAULT_XLSX_OUTPUT_DIR = "outputs"
STATUS_MISSING = "Missing"
STATUS_EXCLUDED = "Excluded"
STATUS_YES = "Yes"
REASON_IGNORE = "Ignore"
REASON_OBSOLETE = "Obsolete"
REASON_NO_PRODUCTIVE_CODE = "No Productive Code"
REASON_FORKED_LIBRARIES = "Forked Libraries"
LOGGER = logging.getLogger("sonar_status_checker")


class ApiError(RuntimeError):
    pass


@dataclass(frozen=True)
class PackageSubmodule:
    folder_name: str
    package_name: str


@dataclass(frozen=True)
class GitHubRepo:
    name: str
    full_name: str
    html_url: str
    archived: bool
    private: bool
    pom_xml_found: bool = False
    package_json_found: bool = False
    package_json_name: Optional[str] = None
    pom_sonar_key: Optional[str] = None
    package_json_sonar_key: Optional[str] = None
    package_submodule_sonar_keys: Tuple[str, ...] = ()
    package_submodules: Tuple[PackageSubmodule, ...] = ()
    excluded: bool = False
    exclusion_reason: str = ""


@dataclass(frozen=True)
class SonarProject:
    key: str
    name: str
    qualifier: str = ""


@dataclass(frozen=True)
class MatchResult:
    present: bool
    match_type: str
    project: Optional[SonarProject] = None
    matched_projects: Tuple[SonarProject, ...] = ()
    missing_submodules: Tuple[str, ...] = ()
    candidates: Tuple[SonarProject, ...] = ()


def load_dotenv(path: str = DEFAULT_ENV_PATH) -> None:
    if not os.path.exists(path):
        return

    with open(path, "r", encoding="utf-8") as dotenv_file:
        for raw_line in dotenv_file:
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue

            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()

            if not key or key in os.environ:
                continue

            if len(value) >= 2 and value[0] == value[-1] and value[0] in {'"', "'"}:
                value = value[1:-1]

            os.environ[key] = value


def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def build_default_xlsx_output_path() -> str:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(DEFAULT_XLSX_OUTPUT_DIR, f"sonar_status_report_{timestamp}.xlsx")


def parse_args() -> argparse.Namespace:
    load_dotenv()
    default_xlsx_output = os.getenv("XLSX_OUTPUT_PATH") or build_default_xlsx_output_path()
    parser = argparse.ArgumentParser(
        description="List GitHub repositories for a team and check whether they exist in Sonar."
    )
    parser.add_argument("--github-org", default=os.getenv("GITHUB_ORG"), help="GitHub organization name.")
    parser.add_argument(
        "--github-team",
        dest="github_team",
        default=os.getenv("GITHUB_TEAM_SLUG"),
        help="GitHub team slug.",
    )
    parser.add_argument(
        "--github-token",
        default=os.getenv("GITHUB_TOKEN"),
        help="GitHub token. Falls back to GITHUB_TOKEN, then `gh auth token`.",
    )
    parser.add_argument(
        "--github-api-url",
        default=os.getenv("GITHUB_API_URL", DEFAULT_GITHUB_API_URL),
        help=f"GitHub API base URL. Defaults to {DEFAULT_GITHUB_API_URL}.",
    )
    parser.add_argument(
        "--github-repo-prefixes",
        default=os.getenv("GITHUB_REPO_PREFIXES", "analytics-,shared-"),
        help="Comma-separated list of GitHub repo name prefixes to include. Empty value disables filtering.",
    )
    parser.add_argument(
        "--github-repo-ignore-list",
        default=os.getenv("GITHUB_REPO_IGNORE_LIST", ""),
        help="Comma-separated list of GitHub repos to ignore. Supports repo name or org/repo name.",
    )
    parser.add_argument(
        "--github-repo-obsolete-list",
        default=os.getenv("GITHUB_REPO_OBSOLETE_LIST", ""),
        help="Comma-separated list of GitHub repos to mark as obsolete. Supports repo name or org/repo name.",
    )
    parser.add_argument(
        "--github-repo-no-productive-code-list",
        default=os.getenv("GITHUB_REPO_NO_PRODUCTIVE_CODE_LIST", ""),
        help="Comma-separated list of GitHub repos to exclude as no productive code. Supports repo name or org/repo name.",
    )
    parser.add_argument(
        "--github-repo-forked-libraries-list",
        default=os.getenv("GITHUB_REPO_FORKED_LIBRARIES_LIST", ""),
        help="Comma-separated list of GitHub repos to exclude as forked libraries. Supports repo name or org/repo name.",
    )
    parser.add_argument("--sonar-url", default=os.getenv("SONAR_URL"), help="Sonar base URL.")
    parser.add_argument(
        "--sonar-token",
        default=os.getenv("SONAR_TOKEN"),
        help="Sonar token. Falls back to SONAR_TOKEN.",
    )
    parser.add_argument(
        "--format",
        choices=("table", "json"),
        default="table",
        help="Output format.",
    )
    parser.add_argument(
        "--xlsx-output",
        default=default_xlsx_output,
        help="Path to the generated XLSX report. Defaults to a timestamped file in outputs/. Use an empty value to disable.",
    )
    parser.add_argument(
        "--only-missing",
        action="store_true",
        help="Only print repositories missing from Sonar.",
    )
    parser.add_argument(
        "--strict-exact",
        action="store_true",
        help="Only allow exact string matches on Sonar project key.",
    )
    return parser.parse_args()


def require_arg(value: Optional[str], flag_name: str) -> str:
    if value:
        return value
    raise SystemExit(f"Missing required value for {flag_name}. See --help.")


def resolve_github_token(cli_token: Optional[str]) -> str:
    if cli_token:
        return cli_token

    try:
        result = subprocess.run(
            ["gh", "auth", "token"],
            check=True,
            capture_output=True,
            text=True,
        )
    except FileNotFoundError as exc:
        raise SystemExit(
            "Missing GitHub credentials. Set --github-token or GITHUB_TOKEN, or install GitHub CLI and run `gh auth login`."
        ) from exc
    except subprocess.CalledProcessError as exc:
        stderr = exc.stderr.strip()
        detail = f" gh said: {stderr}" if stderr else ""
        raise SystemExit(
            "Unable to get a GitHub token from `gh auth token`. Run `gh auth login`, or set --github-token / GITHUB_TOKEN."
            f"{detail}"
        ) from exc

    token = result.stdout.strip()
    if token:
        return token

    raise SystemExit(
        "`gh auth token` returned an empty token. Run `gh auth login`, or set --github-token / GITHUB_TOKEN."
    )


def make_bearer_headers(token: str, extra_headers: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    headers = {
        "Authorization": f"Bearer {token}",
    }
    if extra_headers:
        headers.update(extra_headers)
    return headers


def make_basic_headers(token: str, extra_headers: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    encoded = base64.b64encode(f"{token}:".encode("utf-8")).decode("ascii")
    headers = {
        "Authorization": f"Basic {encoded}",
    }
    if extra_headers:
        headers.update(extra_headers)
    return headers


def request_json(url: str, headers: Dict[str, str]) -> object:
    request = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(request) as response:
            return json.load(response)
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise ApiError(f"{exc.code} {exc.reason} for {url}\n{body}") from exc
    except urllib.error.URLError as exc:
        raise ApiError(f"Failed to reach {url}: {exc.reason}") from exc


def build_url(base_url: str, path: str, query: Dict[str, object]) -> str:
    encoded_query = urllib.parse.urlencode(query)
    return f"{base_url.rstrip('/')}{path}?{encoded_query}"


def parse_csv_list(raw_value: str) -> List[str]:
    return [item.strip() for item in raw_value.split(",") if item.strip()]


def parse_prefixes(raw_value: str) -> List[str]:
    return [prefix.lower() for prefix in parse_csv_list(raw_value)]


def parse_repo_list(raw_value: str) -> List[str]:
    return [item.lower() for item in parse_csv_list(raw_value)]


def repo_matches_list(repo: GitHubRepo, repo_list: Sequence[str]) -> bool:
    repo_name = repo.name.lower()
    repo_full_name = repo.full_name.lower()
    return repo_name in repo_list or repo_full_name in repo_list


def submodule_matches_list(repo: GitHubRepo, submodule: PackageSubmodule, repo_list: Sequence[str]) -> bool:
    candidates = {
        submodule.folder_name.lower(),
        f"packages/{submodule.folder_name}".lower(),
        f"{repo.name}/packages/{submodule.folder_name}".lower(),
        f"{repo.full_name}/packages/{submodule.folder_name}".lower(),
    }
    return any(candidate in repo_list for candidate in candidates)


def fetch_github_team_repos(org: str, team_slug: str, token: str, api_url: str) -> List[GitHubRepo]:
    headers = make_bearer_headers(
        token,
        {
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
        },
    )
    repos: List[GitHubRepo] = []
    page = 1

    while True:
        LOGGER.info("Fetching GitHub team repos page %s for %s/%s", page, org, team_slug)
        url = build_url(
            api_url,
            f"/orgs/{urllib.parse.quote(org)}/teams/{urllib.parse.quote(team_slug)}/repos",
            {
                "per_page": DEFAULT_GITHUB_PAGE_SIZE,
                "page": page,
            },
        )
        payload = request_json(url, headers)
        if not isinstance(payload, list):
            raise ApiError(f"Unexpected GitHub response shape for {url}: {type(payload).__name__}")
        if not payload:
            break

        for item in payload:
            repos.append(
                GitHubRepo(
                    name=item["name"],
                    full_name=item["full_name"],
                    html_url=item["html_url"],
                    archived=item.get("archived", False),
                    private=item.get("private", False),
                )
            )

        if len(payload) < DEFAULT_GITHUB_PAGE_SIZE:
            break
        page += 1

    LOGGER.info("Fetched %s GitHub repos for %s/%s", len(repos), org, team_slug)
    return repos


def fetch_github_repo_path_item(
    repo_path: str,
    full_name: str,
    token: str,
    api_url: str,
) -> Optional[object]:
    owner, separator, repo_name = full_name.partition("/")
    if not separator or not owner or not repo_name:
        raise ApiError(f"Unexpected GitHub repository name: {full_name}")

    url = build_url(
        api_url,
        f"/repos/{urllib.parse.quote(owner)}/{urllib.parse.quote(repo_name)}/contents/{urllib.parse.quote(repo_path)}",
        {},
    )
    request = urllib.request.Request(
        url,
        headers=make_bearer_headers(
            token,
            {
                "Accept": "application/vnd.github+json",
                "X-GitHub-Api-Version": "2022-11-28",
            },
        ),
    )
    try:
        with urllib.request.urlopen(request) as response:
            payload = json.load(response)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return None
        body = exc.read().decode("utf-8", errors="replace")
        raise ApiError(f"{exc.code} {exc.reason} for {url}\n{body}") from exc
    except urllib.error.URLError as exc:
        raise ApiError(f"Failed to reach {url}: {exc.reason}") from exc

    if not isinstance(payload, (dict, list)):
        raise ApiError(f"Unexpected GitHub response shape for {url}: {type(payload).__name__}")

    return payload


def fetch_github_repo_root_file(file_name: str, full_name: str, token: str, api_url: str) -> Optional[Dict[str, object]]:
    payload = fetch_github_repo_path_item(file_name, full_name, token, api_url)
    if payload is None:
        return None
    if not isinstance(payload, dict):
        raise ApiError(f"Unexpected GitHub response shape for {full_name}/{file_name}: {type(payload).__name__}")

    if payload.get("type") != "file":
        return None

    return payload


def fetch_github_repo_directory_entries(
    directory_path: str,
    full_name: str,
    token: str,
    api_url: str,
) -> List[Dict[str, object]]:
    payload = fetch_github_repo_path_item(directory_path, full_name, token, api_url)
    if payload is None:
        return []
    if not isinstance(payload, list):
        return []
    return [item for item in payload if isinstance(item, dict)]


def fetch_github_repo_root_pom(full_name: str, token: str, api_url: str) -> Optional[str]:
    payload = fetch_github_repo_root_file("pom.xml", full_name, token, api_url)
    if payload is None:
        return None

    content = payload.get("content")
    encoding = payload.get("encoding")
    if not isinstance(content, str) or encoding != "base64":
        raise ApiError(f"Unexpected pom.xml payload for {full_name}: missing base64 content.")

    try:
        return base64.b64decode(content).decode("utf-8")
    except (ValueError, UnicodeDecodeError) as exc:
        raise ApiError(f"Unable to decode pom.xml for {full_name}.") from exc


def fetch_github_repo_root_package_json(full_name: str, token: str, api_url: str) -> Optional[str]:
    payload = fetch_github_repo_root_file("package.json", full_name, token, api_url)
    if payload is None:
        return None

    content = payload.get("content")
    encoding = payload.get("encoding")
    if not isinstance(content, str) or encoding != "base64":
        raise ApiError(f"Unexpected package.json payload for {full_name}: missing base64 content.")

    try:
        return base64.b64decode(content).decode("utf-8")
    except (ValueError, UnicodeDecodeError) as exc:
        raise ApiError(f"Unable to decode package.json for {full_name}.") from exc


def fetch_github_repo_package_file(
    package_file_path: str,
    full_name: str,
    token: str,
    api_url: str,
) -> Optional[str]:
    payload = fetch_github_repo_path_item(package_file_path, full_name, token, api_url)
    if payload is None:
        return None
    if not isinstance(payload, dict) or payload.get("type") != "file":
        return None

    content = payload.get("content")
    encoding = payload.get("encoding")
    if not isinstance(content, str) or encoding != "base64":
        raise ApiError(f"Unexpected package file payload for {full_name}:{package_file_path}: missing base64 content.")

    try:
        return base64.b64decode(content).decode("utf-8")
    except (ValueError, UnicodeDecodeError) as exc:
        raise ApiError(f"Unable to decode {package_file_path} for {full_name}.") from exc


def fetch_github_repo_package_submodules(
    full_name: str,
    token: str,
    api_url: str,
) -> Tuple[PackageSubmodule, ...]:
    entries = fetch_github_repo_directory_entries("packages", full_name, token, api_url)
    submodules: List[PackageSubmodule] = []

    for entry in sorted(entries, key=lambda item: str(item.get("name", "")).lower()):
        if entry.get("type") != "dir":
            continue
        folder_name = str(entry.get("name", "")).strip()
        if not folder_name:
            continue
        package_path = f"{entry.get('path', '').rstrip('/')}/package.json"
        if package_path == "/package.json" or package_path == "package.json":
            continue

        package_json_content = fetch_github_repo_package_file(package_path, full_name, token, api_url)
        if not package_json_content:
            continue

        package_sonar_key = derive_sonar_key_from_package_json(package_json_content)
        if package_sonar_key:
            submodules.append(PackageSubmodule(folder_name=folder_name, package_name=package_sonar_key))

    return tuple(submodules)


def filter_github_repos(repos: Sequence[GitHubRepo], prefixes: Sequence[str]) -> List[GitHubRepo]:
    if not prefixes:
        LOGGER.info("GitHub repo prefix filtering disabled; keeping %s repos", len(repos))
        return list(repos)

    filtered_repos: List[GitHubRepo] = []
    for repo in repos:
        repo_name = repo.name.lower()
        if any(repo_name.startswith(prefix) for prefix in prefixes):
            filtered_repos.append(repo)
    LOGGER.info(
        "Filtered GitHub repos by prefixes %s: kept %s of %s repos",
        ",".join(prefixes),
        len(filtered_repos),
        len(repos),
    )
    return filtered_repos


def enrich_github_repos_with_pom_keys(
    repos: Sequence[GitHubRepo],
    token: str,
    api_url: str,
    ignore_list: Sequence[str],
    obsolete_list: Sequence[str],
    no_productive_code_list: Sequence[str],
    forked_libraries_list: Sequence[str],
) -> List[GitHubRepo]:
    enriched_repos: List[GitHubRepo] = []
    total_repos = len(repos)
    for index, repo in enumerate(repos, start=1):
        LOGGER.info("Inspecting repository %s/%s: %s", index, total_repos, repo.full_name)
        pom_content = fetch_github_repo_root_pom(repo.full_name, token, api_url)
        package_json_content = fetch_github_repo_root_package_json(repo.full_name, token, api_url)
        package_json_found = package_json_content is not None
        package_json_name = derive_sonar_key_from_package_json(package_json_content) if package_json_content else None
        package_submodules = fetch_github_repo_package_submodules(repo.full_name, token, api_url) if package_json_found else ()
        package_submodule_sonar_keys = tuple(submodule.package_name for submodule in package_submodules)
        pom_sonar_key = derive_sonar_key_from_pom(pom_content) if pom_content else None
        package_json_sonar_key = package_json_name
        exclusion_reason = ""
        if repo_matches_list(repo, ignore_list):
            exclusion_reason = REASON_IGNORE
        elif repo_matches_list(repo, obsolete_list):
            exclusion_reason = REASON_OBSOLETE
        elif repo_matches_list(repo, forked_libraries_list):
            exclusion_reason = REASON_FORKED_LIBRARIES
        elif repo_matches_list(repo, no_productive_code_list) or (pom_content is None and not package_json_found):
            exclusion_reason = REASON_NO_PRODUCTIVE_CODE
        excluded = bool(exclusion_reason)
        LOGGER.info(
            "Repository %s inspection complete: pom_xml_found=%s package_json_found=%s pom_sonar_key=%s package_json_sonar_key=%s package_submodule_count=%s excluded=%s",
            repo.full_name,
            pom_content is not None,
            package_json_found,
            pom_sonar_key or "",
            package_json_sonar_key or "",
            len(package_submodule_sonar_keys),
            excluded,
        )
        enriched_repos.append(
            GitHubRepo(
                name=repo.name,
                full_name=repo.full_name,
                html_url=repo.html_url,
                archived=repo.archived,
                private=repo.private,
                pom_xml_found=pom_content is not None,
                package_json_found=package_json_found,
                package_json_name=package_json_name,
                pom_sonar_key=pom_sonar_key,
                package_json_sonar_key=package_json_sonar_key,
                package_submodule_sonar_keys=package_submodule_sonar_keys,
                package_submodules=package_submodules,
                excluded=excluded,
                exclusion_reason=exclusion_reason,
            )
        )
    return enriched_repos


def fetch_sonar_projects(sonar_url: str, token: str) -> List[SonarProject]:
    headers = make_basic_headers(token)
    endpoints = ("/api/projects/search", "/api/components/search_projects")
    last_error: Optional[Exception] = None

    for endpoint in endpoints:
        try:
            return fetch_sonar_projects_from_endpoint(sonar_url, headers, endpoint)
        except ApiError as exc:
            last_error = exc
            continue

    if last_error is None:
        raise ApiError("Unable to fetch Sonar projects.")
    raise last_error


def fetch_sonar_projects_from_endpoint(
    sonar_url: str,
    headers: Dict[str, str],
    endpoint: str,
) -> List[SonarProject]:
    projects: List[SonarProject] = []
    page = 1

    while True:
        LOGGER.info("Fetching Sonar projects page %s from %s", page, endpoint)
        url = build_url(
            sonar_url,
            endpoint,
            {
                "ps": DEFAULT_SONAR_PAGE_SIZE,
                "p": page,
            },
        )
        payload = request_json(url, headers)
        if not isinstance(payload, dict):
            raise ApiError(f"Unexpected Sonar response shape for {url}: {type(payload).__name__}")

        components = payload.get("components")
        if not isinstance(components, list):
            raise ApiError(f"Unexpected Sonar response body for {url}: missing components array.")

        for item in components:
            projects.append(
                SonarProject(
                    key=item["key"],
                    name=item["name"],
                    qualifier=item.get("qualifier", ""),
                )
            )

        paging = payload.get("paging", {})
        total = paging.get("total")
        if not isinstance(total, int):
            if len(components) < DEFAULT_SONAR_PAGE_SIZE:
                break
        else:
            if page * DEFAULT_SONAR_PAGE_SIZE >= total:
                break
        page += 1

    LOGGER.info("Fetched %s Sonar projects from %s", len(projects), endpoint)
    return projects


def normalize(value: str) -> str:
    return "".join(character.lower() for character in value if character.isalnum())


def first_unique(items: Sequence[SonarProject]) -> Optional[SonarProject]:
    if len(items) == 1:
        return items[0]
    return None


def xml_child_text(parent: Optional[ET.Element], tag_name: str) -> Optional[str]:
    if parent is None:
        return None

    for child in parent:
        if child.tag.rsplit("}", 1)[-1] == tag_name:
            text = child.text.strip() if child.text else ""
            return text or None
    return None


def xml_named_child(parent: Optional[ET.Element], tag_name: str) -> Optional[ET.Element]:
    if parent is None:
        return None

    for child in parent:
        if child.tag.rsplit("}", 1)[-1] == tag_name:
            return child
    return None


def resolve_pom_value(value: Optional[str], variables: Dict[str, str]) -> Optional[str]:
    if not value:
        return value

    resolved = value.strip()
    for _ in range(10):
        start = resolved.find("${")
        end = resolved.find("}", start + 2)
        if start == -1 or end == -1:
            break

        variable_name = resolved[start + 2 : end]
        variable_value = variables.get(variable_name)
        if variable_value is None:
            break

        resolved = f"{resolved[:start]}{variable_value}{resolved[end + 1 :]}"

    return resolved


def derive_sonar_key_from_pom(pom_content: str) -> Optional[str]:
    try:
        root = ET.fromstring(pom_content)
    except ET.ParseError:
        return None

    project_group_id = xml_child_text(root, "groupId")
    artifact_id = xml_child_text(root, "artifactId")
    parent = xml_named_child(root, "parent")
    parent_group_id = xml_child_text(parent, "groupId")

    properties = xml_named_child(root, "properties")
    property_values: Dict[str, str] = {}
    if properties is not None:
        for child in properties:
            property_name = child.tag.rsplit("}", 1)[-1]
            property_text = child.text.strip() if child.text else ""
            if property_text:
                property_values[property_name] = property_text

    variables = {
        **property_values,
        "project.groupId": project_group_id or parent_group_id or "",
        "pom.groupId": project_group_id or parent_group_id or "",
        "parent.groupId": parent_group_id or "",
        "project.artifactId": artifact_id or "",
        "pom.artifactId": artifact_id or "",
    }

    resolved_group_id = resolve_pom_value(project_group_id or parent_group_id, variables)
    resolved_artifact_id = resolve_pom_value(artifact_id, variables)
    if not resolved_group_id or not resolved_artifact_id:
        return None
    if "${" in resolved_group_id or "${" in resolved_artifact_id:
        return None

    return f"{resolved_group_id}:{resolved_artifact_id}"


def derive_sonar_key_from_package_json(package_json_content: str) -> Optional[str]:
    try:
        payload = json.loads(package_json_content)
    except json.JSONDecodeError:
        return None

    if not isinstance(payload, dict):
        return None

    package_name = payload.get("name")
    if not isinstance(package_name, str):
        return None

    package_name = package_name.strip()
    return package_name or None


def strip_repo_prefix(name: str) -> Optional[str]:
    if "-" not in name:
        return None

    _, stripped_name = name.split("-", 1)
    if not stripped_name or stripped_name == name:
        return None
    return stripped_name


def build_repo_match_candidates(repo: GitHubRepo) -> List[Tuple[str, str]]:
    candidates: List[Tuple[str, str]] = []
    if repo.pom_sonar_key:
        candidates.append(("pom_sonar_key", repo.pom_sonar_key))
    if repo.package_json_sonar_key:
        candidates.append(("package_json_sonar_key", repo.package_json_sonar_key))
    candidates.extend(
        [
            ("full_name", repo.full_name),
            ("name", repo.name),
        ]
    )
    stripped_name = strip_repo_prefix(repo.name)
    if stripped_name:
        candidates.append(("name_without_prefix", stripped_name))
        owner, _, _ = repo.full_name.partition("/")
        if owner:
            candidates.append(("full_name_without_prefix", f"{owner}/{stripped_name}"))
    return candidates


def build_sonar_key_index(projects: Sequence[SonarProject]) -> Dict[str, List[SonarProject]]:
    index: Dict[str, List[SonarProject]] = {}
    for project in projects:
        index.setdefault(project.key.lower(), []).append(project)
    return index


def build_normalized_sonar_key_index(projects: Sequence[SonarProject]) -> Dict[str, List[SonarProject]]:
    index: Dict[str, List[SonarProject]] = {}
    for project in projects:
        normalized = normalize(project.key)
        if normalized:
            index.setdefault(normalized, []).append(project)
    return index


def build_sonar_name_index(projects: Sequence[SonarProject]) -> Dict[str, List[SonarProject]]:
    index: Dict[str, List[SonarProject]] = {}
    for project in projects:
        index.setdefault(project.name.lower(), []).append(project)
    return index


def build_normalized_sonar_name_index(projects: Sequence[SonarProject]) -> Dict[str, List[SonarProject]]:
    index: Dict[str, List[SonarProject]] = {}
    for project in projects:
        normalized = normalize(project.name)
        if normalized:
            index.setdefault(normalized, []).append(project)
    return index


def intersect_projects(
    left_projects: Sequence[SonarProject],
    right_projects: Sequence[SonarProject],
) -> Tuple[SonarProject, ...]:
    right_keys = {project.key for project in right_projects}
    return tuple(project for project in left_projects if project.key in right_keys)


def match_sonar_project_key_and_name(
    candidate_label: str,
    key_candidate: str,
    name_candidate: str,
    sonar_key_index: Dict[str, List[SonarProject]],
    normalized_sonar_key_index: Dict[str, List[SonarProject]],
    sonar_name_index: Dict[str, List[SonarProject]],
    normalized_sonar_name_index: Dict[str, List[SonarProject]],
    strict_exact: bool,
) -> MatchResult:
    exact_matches = intersect_projects(
        sonar_key_index.get(key_candidate.lower(), []),
        sonar_name_index.get(name_candidate.lower(), []),
    )
    unique_exact = first_unique(exact_matches)
    if unique_exact:
        return MatchResult(present=True, match_type=f"exact:key+name:{candidate_label}", project=unique_exact)
    if len(exact_matches) > 1:
        return MatchResult(
            present=False,
            match_type=f"ambiguous:exact:key+name:{candidate_label}",
            candidates=tuple(exact_matches),
        )

    if strict_exact:
        return MatchResult(present=False, match_type="missing")

    normalized_key_candidate = normalize(key_candidate)
    normalized_name_candidate = normalize(name_candidate)
    if not normalized_key_candidate or not normalized_name_candidate:
        return MatchResult(present=False, match_type="missing")

    normalized_matches = intersect_projects(
        normalized_sonar_key_index.get(normalized_key_candidate, []),
        normalized_sonar_name_index.get(normalized_name_candidate, []),
    )
    unique_normalized = first_unique(normalized_matches)
    if unique_normalized:
        return MatchResult(
            present=True,
            match_type=f"normalized:key+name:{candidate_label}",
            project=unique_normalized,
        )
    if len(normalized_matches) > 1:
        return MatchResult(
            present=False,
            match_type=f"ambiguous:normalized:key+name:{candidate_label}",
            candidates=tuple(normalized_matches),
        )

    return MatchResult(present=False, match_type="missing")


def match_sonar_key_candidate(
    candidate_label: str,
    candidate_value: str,
    sonar_key_index: Dict[str, List[SonarProject]],
    normalized_sonar_key_index: Dict[str, List[SonarProject]],
    strict_exact: bool,
) -> MatchResult:
    exact_matches = sonar_key_index.get(candidate_value.lower(), [])
    unique_exact = first_unique(exact_matches)
    if unique_exact:
        return MatchResult(present=True, match_type=f"exact:key:{candidate_label}", project=unique_exact)
    if len(exact_matches) > 1:
        return MatchResult(
            present=False,
            match_type=f"ambiguous:exact:key:{candidate_label}",
            candidates=tuple(exact_matches),
        )

    if strict_exact:
        return MatchResult(present=False, match_type="missing")

    normalized_candidate = normalize(candidate_value)
    if not normalized_candidate:
        return MatchResult(present=False, match_type="missing")

    normalized_matches = normalized_sonar_key_index.get(normalized_candidate, [])
    unique_normalized = first_unique(normalized_matches)
    if unique_normalized:
        return MatchResult(
            present=True,
            match_type=f"normalized:key:{candidate_label}",
            project=unique_normalized,
        )
    if len(normalized_matches) > 1:
        return MatchResult(
            present=False,
            match_type=f"ambiguous:normalized:key:{candidate_label}",
            candidates=tuple(normalized_matches),
        )

    return MatchResult(present=False, match_type="missing")


def match_repo_to_sonar(
    repo: GitHubRepo,
    sonar_key_index: Dict[str, List[SonarProject]],
    normalized_sonar_key_index: Dict[str, List[SonarProject]],
    sonar_name_index: Dict[str, List[SonarProject]],
    normalized_sonar_name_index: Dict[str, List[SonarProject]],
    ignore_list: Sequence[str],
    obsolete_list: Sequence[str],
    no_productive_code_list: Sequence[str],
    forked_libraries_list: Sequence[str],
    strict_exact: bool,
) -> MatchResult:
    if repo.package_json_found and repo.package_json_name:
        js_root_match = match_sonar_project_key_and_name(
            "package_json_root",
            repo.name,
            repo.package_json_name,
            sonar_key_index,
            normalized_sonar_key_index,
            sonar_name_index,
            normalized_sonar_name_index,
            strict_exact,
        )
        if js_root_match.present or js_root_match.candidates:
            return js_root_match

    for candidate_label, candidate_value in build_repo_match_candidates(repo):
        candidate_match = match_sonar_key_candidate(
            candidate_label,
            candidate_value,
            sonar_key_index,
            normalized_sonar_key_index,
            strict_exact,
        )
        if candidate_match.present or candidate_match.candidates:
            return candidate_match

    if repo.package_json_found and repo.package_submodules:
        matched_projects: List[SonarProject] = []
        matched_project_keys = set()
        missing_submodules: List[str] = []
        for submodule in repo.package_submodules:
            if (
                submodule_matches_list(repo, submodule, ignore_list)
                or submodule_matches_list(repo, submodule, obsolete_list)
                or submodule_matches_list(repo, submodule, no_productive_code_list)
                or submodule_matches_list(repo, submodule, forked_libraries_list)
            ):
                continue

            submodule_match = match_sonar_project_key_and_name(
                f"package_submodule:{submodule.folder_name}",
                submodule.folder_name,
                submodule.package_name,
                sonar_key_index,
                normalized_sonar_key_index,
                sonar_name_index,
                normalized_sonar_name_index,
                strict_exact,
            )
            if submodule_match.present and submodule_match.project is not None:
                if submodule_match.project.key not in matched_project_keys:
                    matched_projects.append(submodule_match.project)
                    matched_project_keys.add(submodule_match.project.key)
                continue

            if submodule_match.candidates:
                return MatchResult(
                    present=False,
                    match_type=submodule_match.match_type,
                    candidates=submodule_match.candidates,
                )

            missing_submodules.append(submodule.folder_name)

        if missing_submodules:
            return MatchResult(
                present=False,
                match_type="missing:package_submodules",
                missing_submodules=tuple(missing_submodules),
            )

        return MatchResult(
            present=True,
            match_type="package_submodules:all_present",
            matched_projects=tuple(matched_projects),
        )

    return MatchResult(present=False, match_type="missing")


def build_rows(repos: Sequence[GitHubRepo], match_results: Dict[str, MatchResult]) -> List[Dict[str, object]]:
    rows: List[Dict[str, object]] = []
    for repo in repos:
        match = match_results.get(repo.full_name)
        project = match.project if match is not None else None
        matched_projects = match.matched_projects if match is not None else ()
        if repo.excluded:
            present_in_sonar = STATUS_EXCLUDED
            reason = repo.exclusion_reason
        elif match is not None and match.present:
            present_in_sonar = STATUS_YES
            reason = ""
        elif match is not None and match.match_type == "missing:package_submodules" and match.missing_submodules:
            present_in_sonar = STATUS_MISSING
            reason = ", ".join(match.missing_submodules)
        else:
            present_in_sonar = STATUS_MISSING
            reason = ""
        row = {
            "repo": repo.full_name,
            "repo_url": repo.html_url,
            "archived": repo.archived,
            "private": repo.private,
            "pom_xml_found": repo.pom_xml_found,
            "package_json_found": repo.package_json_found,
            "expected_sonar_key": repo.pom_sonar_key or repo.package_json_sonar_key or "",
            "pom_sonar_key": repo.pom_sonar_key or "",
            "package_json_sonar_key": repo.package_json_sonar_key or "",
            "present_in_sonar": present_in_sonar,
            "reason": reason,
            "match_type": match.match_type if match is not None else "excluded",
            "sonar_key": ", ".join(item.key for item in matched_projects) if matched_projects else (project.key if project else ""),
            "sonar_name": ", ".join(item.name for item in matched_projects) if matched_projects else (project.name if project else ""),
            "ambiguous_candidates": [candidate.key for candidate in match.candidates] if match is not None else [],
        }
        rows.append(row)
    return rows


def render_table(rows: Sequence[Dict[str, object]]) -> str:
    if not rows:
        return "No rows to display."

    headers = ["repo", "present_in_sonar", "reason", "match_type", "sonar_name"]
    rendered_rows = [[str(row[column]) for column in headers] for row in rows]
    widths = [len(header) for header in headers]

    for row in rendered_rows:
        for index, value in enumerate(row):
            widths[index] = max(widths[index], len(value))

    def render_line(values: Iterable[str]) -> str:
        return " | ".join(value.ljust(widths[index]) for index, value in enumerate(values))

    separator = "-+-".join("-" * width for width in widths)
    lines = [render_line(headers), separator]
    for row in rendered_rows:
        lines.append(render_line(row))
    return "\n".join(lines)


def sort_rows(rows: Sequence[Dict[str, object]]) -> List[Dict[str, object]]:
    status_order = {
        STATUS_MISSING: 0,
        STATUS_EXCLUDED: 1,
        STATUS_YES: 2,
    }
    return sorted(
        rows,
        key=lambda row: (
            status_order.get(str(row["present_in_sonar"]), 99),
            str(row["reason"]).lower(),
            str(row["repo"]).lower(),
        ),
    )


def resolve_node_binary() -> Optional[str]:
    for candidate in (
        os.getenv("NODE_BINARY"),
        os.getenv("CODEX_NODE_PATH"),
        shutil.which("node"),
    ):
        if candidate and os.path.exists(candidate):
            return candidate
    return None


def run_xlsx_export_command(command: Sequence[str], working_directory: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        list(command),
        check=False,
        cwd=working_directory,
        capture_output=True,
        text=True,
    )


def is_wasm_exception_handling_error(process: subprocess.CompletedProcess[str]) -> bool:
    combined_output = "\n".join(
        value for value in (process.stdout or "", process.stderr or "") if value
    ).lower()
    return (
        "unexpected section <tag>" in combined_output
        or "experimental-wasm-eh" in combined_output
        or "webassembly.compile()" in combined_output
        or "wasm exception handling" in combined_output
        or "mono_wasm" in combined_output
    )


def format_subprocess_output(process: subprocess.CompletedProcess[str]) -> str:
    output_parts = []
    if process.stdout and process.stdout.strip():
        output_parts.append(process.stdout.strip())
    if process.stderr and process.stderr.strip():
        output_parts.append(process.stderr.strip())
    return "\n".join(output_parts)


def export_results_to_xlsx(payload: Dict[str, object], xlsx_output: str) -> None:
    if not xlsx_output:
        LOGGER.info("XLSX export disabled")
        return

    node_binary = resolve_node_binary()
    if node_binary is None:
        raise RuntimeError("Unable to find a Node.js binary for XLSX export.")

    exporter_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "export_results_to_excel.mjs")
    if not os.path.exists(exporter_path):
        raise RuntimeError(f"Missing XLSX exporter script: {exporter_path}")

    output_path = os.path.abspath(xlsx_output)
    output_dir = os.path.dirname(output_path)
    os.makedirs(output_dir, exist_ok=True)

    temp_json_path = ""
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            suffix=".json",
            prefix="sonar_status_",
            dir=output_dir,
            delete=False,
        ) as temp_json_file:
            json.dump(payload, temp_json_file, indent=2)
            temp_json_path = temp_json_file.name

        LOGGER.info("Exporting XLSX report to %s", output_path)
        working_directory = os.path.dirname(os.path.abspath(__file__))
        command = [node_binary, exporter_path, temp_json_path, output_path]
        process = run_xlsx_export_command(command, working_directory)
        if process.returncode != 0 and is_wasm_exception_handling_error(process):
            LOGGER.warning(
                "XLSX export hit a WebAssembly compatibility issue with %s; retrying with --experimental-wasm-eh",
                node_binary,
            )
            process = run_xlsx_export_command(
                [node_binary, "--experimental-wasm-eh", exporter_path, temp_json_path, output_path],
                working_directory,
            )

        if process.returncode != 0:
            formatted_output = format_subprocess_output(process)
            if formatted_output:
                LOGGER.error("XLSX exporter output:\n%s", formatted_output)
            raise RuntimeError(f"XLSX export failed with exit code {process.returncode}.")

        if process.stderr and process.stderr.strip():
            LOGGER.warning("%s", process.stderr.strip())
        if process.stdout and process.stdout.strip():
            LOGGER.info("%s", process.stdout.strip())
        LOGGER.info("XLSX report written to %s", output_path)
    finally:
        if temp_json_path and os.path.exists(temp_json_path):
            os.unlink(temp_json_path)


def main() -> int:
    configure_logging()
    args = parse_args()

    github_org = require_arg(args.github_org, "--github-org or GITHUB_ORG")
    github_team = require_arg(args.github_team, "--github-team or GITHUB_TEAM_SLUG")
    github_token = resolve_github_token(args.github_token)
    github_repo_prefixes = parse_prefixes(args.github_repo_prefixes)
    github_repo_ignore_list = parse_repo_list(args.github_repo_ignore_list)
    github_repo_obsolete_list = parse_repo_list(args.github_repo_obsolete_list)
    github_repo_no_productive_code_list = parse_repo_list(args.github_repo_no_productive_code_list)
    github_repo_forked_libraries_list = parse_repo_list(args.github_repo_forked_libraries_list)
    xlsx_output = args.xlsx_output.strip()
    sonar_url = require_arg(args.sonar_url, "--sonar-url or SONAR_URL")
    sonar_token = require_arg(args.sonar_token, "--sonar-token or SONAR_TOKEN")

    LOGGER.info(
        "Starting Sonar status check for GitHub org=%s team=%s prefixes=%s ignore=%s obsolete=%s no_productive_code=%s forked_libraries=%s format=%s xlsx_output=%s only_missing=%s strict_exact=%s",
        github_org,
        github_team,
        github_repo_prefixes,
        github_repo_ignore_list,
        github_repo_obsolete_list,
        github_repo_no_productive_code_list,
        github_repo_forked_libraries_list,
        args.format,
        xlsx_output,
        args.only_missing,
        args.strict_exact,
    )

    try:
        fetched_repos = fetch_github_team_repos(github_org, github_team, github_token, args.github_api_url)
        filtered_repos = filter_github_repos(fetched_repos, github_repo_prefixes)
        repos = enrich_github_repos_with_pom_keys(
            filtered_repos,
            github_token,
            args.github_api_url,
            github_repo_ignore_list,
            github_repo_obsolete_list,
            github_repo_no_productive_code_list,
            github_repo_forked_libraries_list,
        )
        sonar_projects = fetch_sonar_projects(sonar_url, sonar_token)
    except ApiError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    sonar_key_index = build_sonar_key_index(sonar_projects)
    normalized_sonar_key_index = build_normalized_sonar_key_index(sonar_projects)
    sonar_name_index = build_sonar_name_index(sonar_projects)
    normalized_sonar_name_index = build_normalized_sonar_name_index(sonar_projects)
    visible_repos = [repo for repo in repos if repo.exclusion_reason != REASON_IGNORE]
    included_repos = [repo for repo in visible_repos if not repo.excluded]
    excluded_repos = [repo for repo in visible_repos if repo.excluded]
    ignored_repos = [repo for repo in repos if repo.exclusion_reason == REASON_IGNORE]
    LOGGER.info(
        "Prepared %s included repos, %s excluded repos, and %s ignored repos for Sonar matching",
        len(included_repos),
        len(excluded_repos),
        len(ignored_repos),
    )
    match_results = {
        repo.full_name: match_repo_to_sonar(
            repo,
            sonar_key_index,
            normalized_sonar_key_index,
            sonar_name_index,
            normalized_sonar_name_index,
            github_repo_ignore_list,
            github_repo_obsolete_list,
            github_repo_no_productive_code_list,
            github_repo_forked_libraries_list,
            args.strict_exact,
        )
        for repo in included_repos
    }
    LOGGER.info("Completed Sonar matching for %s repositories", len(match_results))
    all_rows = sort_rows(build_rows(visible_repos, match_results))
    rows = all_rows

    if args.only_missing:
        rows = [row for row in rows if row["present_in_sonar"] == STATUS_MISSING]
        LOGGER.info("Filtered result rows to missing-only output: %s rows", len(rows))

    missing_count = sum(1 for row in all_rows if row["present_in_sonar"] == STATUS_MISSING)
    present_count = sum(1 for row in all_rows if row["present_in_sonar"] == STATUS_YES)
    excluded_count = sum(1 for row in all_rows if row["present_in_sonar"] == STATUS_EXCLUDED)
    ambiguous_count = sum(1 for row in all_rows if str(row["match_type"]).startswith("ambiguous:"))
    excluded_reports = [
        {
            "repo": repo.full_name,
            "reason": repo.exclusion_reason,
        }
        for repo in excluded_repos
    ]
    summary = {
        "github_org": github_org,
        "github_team": github_team,
        "github_repo_count": len(visible_repos),
        "github_repo_total_count": len(fetched_repos),
        "github_repo_prefixes": github_repo_prefixes,
        "github_repo_obsolete_list": github_repo_obsolete_list,
        "github_repo_no_productive_code_list": github_repo_no_productive_code_list,
        "github_repo_forked_libraries_list": github_repo_forked_libraries_list,
        "excluded_reports": excluded_reports,
        "github_repo_with_pom_count": sum(1 for repo in included_repos if repo.pom_xml_found),
        "github_repo_with_package_json_count": sum(1 for repo in included_repos if repo.package_json_found),
        "github_repo_with_pom_key_count": sum(1 for repo in included_repos if repo.pom_sonar_key),
        "github_repo_with_package_json_key_count": sum(1 for repo in included_repos if repo.package_json_sonar_key),
        "excluded_count": excluded_count,
        "reported_repo_count": len(rows),
        "sonar_project_count": len(sonar_projects),
        "present_count": present_count,
        "missing_count": missing_count,
        "ambiguous_count": ambiguous_count,
        "strict_exact": args.strict_exact,
        "xlsx_output": os.path.abspath(xlsx_output) if xlsx_output else "",
    }
    LOGGER.info(
        "Summary prepared: included=%s excluded=%s present=%s missing=%s ambiguous=%s reported=%s",
        len(included_repos),
        len(excluded_repos),
        present_count,
        missing_count,
        ambiguous_count,
        len(rows),
    )

    try:
        export_results_to_xlsx({"summary": summary, "results": rows}, xlsx_output)
    except RuntimeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    if args.format == "json":
        print(json.dumps({"summary": summary, "results": rows}, indent=2))
    else:
        print(render_table(rows))
        print()
        print(json.dumps(summary, indent=2))

    LOGGER.info("Sonar status check finished")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
