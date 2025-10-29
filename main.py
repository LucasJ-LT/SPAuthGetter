from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.user_credential import UserCredential
import os
import csv
import sys


# 設定
SITE_URL = "https://analog.sharepoint.com/sites/BizPlanning"
USERNAME = os.environ.get("SP_USER") or "Longtui.Jia@analog.com"
PASSWORD = os.environ.get("SP_PASS") or 'Wsxrfvyhn2"'
OUT_CSV = "sp_permissions_dump.csv"

def collect_role_assignments(target):
    """
    [(principal_login, principal_title, [role_names]), ...] のリストを返す
    """
    try:
        target.role_assignments.get().execute_query()
    except Exception:
        return []

    result = []
    for ra in target.role_assignments:  # RoleAssignment objects
        try:
            principal = getattr(ra, "principal", None) or getattr(ra, "member", None)
            if principal is not None:
                principal.get().execute_query()
            bindings = getattr(ra, "role_definition_bindings", None)
            if bindings is not None:
                bindings.get().execute_query()
                role_names = [r.properties.get("Name") or getattr(r, "name", None) for r in bindings]
            else:
                role_names = []
            login = principal.properties.get("LoginName") if principal is not None else None
            title = principal.properties.get("Title") if principal is not None else None
            result.append((login, title, role_names))
        except Exception:
            continue
    return result

def walk_folder(folder, path, writer):
    folder.expand(["Folders", "Files", "ListItemAllFields"]).get().execute_query()

    item = folder.list_item_all_fields
    if item is not None:
        perms = collect_role_assignments(item)
        for login, title, roles in perms:
            writer.writerow([path, "Folder", folder.properties.get("ServerRelativeUrl"), login, title, ";".join(roles)])

    for f in folder.files:
        try:
            f.list_item_all_fields.get().execute_query()
            perms = collect_role_assignments(f.list_item_all_fields)
            for login, title, roles in perms:
                writer.writerow([path + "/" + f.properties.get("Name"), "File", f.properties.get("ServerRelativeUrl"), login, title, ";".join(roles)])
        except Exception:
            continue

    for sub in folder.folders:
        walk_folder(sub, path + "/" + sub.properties.get("Name"), writer)

def main():
    print("SharePoint クライアントを初期化中...")
    ctx = ClientContext(SITE_URL).with_credentials(UserCredential(USERNAME, PASSWORD))
    
    print("権限情報の取得を開始...")
    with open(OUT_CSV, mode="w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["ItemPath", "ItemType", "ServerRelativeUrl", "PrincipalLogin", "PrincipalTitle", "Roles"])

        try:
            ctx.web.get().execute_query()
            web_perms = collect_role_assignments(ctx.web)
            for login, title, roles in web_perms:
                writer.writerow(["<site>", "Web", ctx.web.properties.get("ServerRelativeUrl"), login, title, ";".join(roles)])
        except Exception as e:
            print("サイトの権限取得に失敗しました:", e, file=sys.stderr)

        lists = ctx.web.lists.get().execute_query()
        for sp_list in lists:
            base_template = sp_list.properties.get("BaseTemplate")
            if base_template not in (101,):  # ドキュメントライブラリのみ処理
                continue
            try:
                root = sp_list.root_folder.get().execute_query()
                root_folder = sp_list.root_folder
                walk_folder(root_folder, sp_list.properties.get("Title"), writer)
            except Exception as e:
                print(f"ドキュメントライブラリの処理中にエラーが発生しました: {e}", file=sys.stderr)
                continue

    print("エクスポートが完了しました:", OUT_CSV)

if __name__ == "__main__":
    main()


