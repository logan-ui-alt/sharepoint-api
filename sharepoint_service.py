import os
from office365.runtime.auth.user_credential import UserCredential
from office365.sharepoint.client_context import ClientContext
from config import Config


class SharePointService:

    def __init__(self):
        self.site_url = Config.SHAREPOINT_SITE_URL
        self.username = Config.USERNAME
        self.password = Config.PASSWORD
        self.library = Config.DOCUMENT_LIBRARY

        self.ctx = ClientContext(self.site_url).with_credentials(
            UserCredential(self.username, self.password)
        )

    def create_folder_if_not_exists(self, folder_path):
        """
        Create SharePoint folder if it does not exist
        """
        folders = folder_path.split("/")
        current_path = self.library

        for folder in folders:
            current_path = f"{current_path}/{folder}"

            try:
                self.ctx.web.get_folder_by_server_relative_url(current_path).get().execute_query()
            except Exception:
                parent = "/".join(current_path.split("/")[:-1])
                folder_name = folder

                parent_folder = self.ctx.web.get_folder_by_server_relative_url(parent)
                parent_folder.folders.add(folder_name)
                self.ctx.execute_query()

        return current_path

    def upload_file(self, local_file_path, folder_path):
        """
        Upload file to SharePoint
        """
        if not os.path.exists(local_file_path):
            raise FileNotFoundError("File not found on local system")

        file_name = os.path.basename(local_file_path)

        target_folder_path = self.create_folder_if_not_exists(folder_path)

        with open(local_file_path, "rb") as file_content:
            target_folder = self.ctx.web.get_folder_by_server_relative_url(
                target_folder_path
            )
            target_folder.upload_file(file_name, file_content.read()).execute_query()

        return {
            "message": "File uploaded successfully",
            "file_name": file_name,
            "folder": folder_path
        }