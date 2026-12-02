# 前置且去重
_path_prepend() {
case ":${PATH:-}:" in
*":$1:"*) ;;
*) PATH="$1:${PATH:-}" ;;
esac
}
_ld_prepend() {
case ":${LD_LIBRARY_PATH:-}:" in
*":$1:"*) ;;
*) LD_LIBRARY_PATH="$1:${LD_LIBRARY_PATH:-}" ;;
esac
}
# 去重 + 去空项
_dedup_colon_list() {
local old="$1" result="" item
local -a __items
IFS=':' read -ra __items <<< "$old"
for item in "${__items[@]}"; do
[ -z "$item" ] && continue
case ":$result:" in
*":$item:"*) ;;
*) result="${result:+$result:}$item" ;;
esac
done
printf '%s' "$result"
}
