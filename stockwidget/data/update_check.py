import requests

from stockwidget.core.updates import DEVELOPMENT, REPOSITORY, STABLE, Release, select_release
from stockwidget.data.network_errors import report_request_error
from stockwidget.diagnostics import log_error


def project_links(use_gitee: bool = False) -> dict[str, str]:
    """返回 GitHub 或 Gitee 上的项目链接。"""
    if use_gitee:
        project = f"https://gitee.com/{REPOSITORY}"
        return {
            "project": project,
            "releases": project + "/releases",
            "license": project + "/blob/main/LICENSE",
            "issues": project + "/issues",
            "readme": project,
        }
    project = f"https://github.com/{REPOSITORY}"
    return {
        "project": project,
        "releases": project + "/releases",
        "license": project + "/blob/main/LICENSE",
        "issues": project + "/issues",
        "readme": project + "#readme",
    }


def github_available(timeout=5) -> bool:
    try:
        response = requests.get(
            "https://github.com/",
            timeout=timeout,
            headers={"User-Agent": "Mozilla/5.0"},
        )
        if not response.ok:
            raise requests.HTTPError(response=response)
        if "GitHub" not in response.text:
            log_error("GitHub 可用性检查响应异常")
            return False
        return True
    except requests.RequestException as exc:
        report_request_error("GitHub 可用性检查", exc)
        return False


def find_release(channel=STABLE, *, errors: list[str] | None = None) -> Release | None:
    """稳定版使用最新正式发布，开发版同时包含预发布。"""
    sources = (("GitHub", "https://api.github.com"), ("Gitee", "https://gitee.com/api/v5"))
    for source, base in sources:
        url = f"{base}/repos/{REPOSITORY}/releases"
        listing = channel == DEVELOPMENT
        try:
            response = requests.get(
                url + ("?per_page=50" if listing else "/latest"),
                timeout=(2.5, 5), headers={"User-Agent": "StockWidget"},
            )
            if response.status_code != 200:
                raise requests.HTTPError(response=response)
            data = response.json()
            if isinstance(data, list if listing else dict):
                release = select_release(data if listing else [data], channel, source)
                if release:
                    return release
                message = "未找到符合检查范围的版本"
            else:
                message = "响应内容不是版本信息"
                log_error(f"{source} 更新检查 · {message}")
        except requests.RequestException as exc:
            message = report_request_error(f"{source} 更新检查", exc)
        except ValueError:
            message = "响应不是有效 JSON"
            log_error(f"{source} 更新检查 · {message}")
        if errors is not None:
            errors.append(f"{source}：{message}")
    return None


def get_latest_release(*, errors: list[str] | None = None, channel=STABLE) -> str | None:
    release = find_release(channel, errors=errors)
    return release.version if release else None


def get_update_info(current_version, *, errors: list[str] | None = None, channel=STABLE) -> tuple[bool, str | None]:
    release = find_release(channel, errors=errors)
    return (release.newer_than(current_version), release.version) if release else (False, None)
