#!/usr/bin/env bash
#
# SSL 证书过期检测 - 启动脚本
# 自动检测/创建 Python 虚拟环境、安装依赖，并运行检测脚本
#

set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="${SCRIPT_DIR}/.venv"
REQUIREMENTS="${SCRIPT_DIR}/requirements.txt"
MAIN_SCRIPT="${SCRIPT_DIR}/check_ssl_cert.py"

# 检测虚拟环境是否存在
ensure_venv() {
    if [[ -x "${VENV_DIR}/bin/python" ]]; then
        return 0
    fi
    echo "[run_ssl_check] 未检测到虚拟环境，正在创建..."
    python3 -m venv "${VENV_DIR}"
    echo "[run_ssl_check] 虚拟环境已创建: ${VENV_DIR}"
}

# 安装/更新依赖
install_deps() {
    if [[ ! -f "${REQUIREMENTS}" ]]; then
        echo "[run_ssl_check] 未找到 requirements.txt，跳过依赖安装"
        return 0
    fi
    echo "[run_ssl_check] 安装依赖: ${REQUIREMENTS}"
    "${VENV_DIR}/bin/pip" install -q --upgrade pip
    "${VENV_DIR}/bin/pip" install -q -r "${REQUIREMENTS}"
    echo "[run_ssl_check] 依赖安装完成"
}

# 主流程
main() {
    ensure_venv
    install_deps
    echo ""
    exec "${VENV_DIR}/bin/python" "${MAIN_SCRIPT}" "$@"
}

main "$@"
