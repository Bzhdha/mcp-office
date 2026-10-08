' Garde la distribution WSL active (Docker et le serveur MCP Office y tournent), sans fenetre.
CreateObject("WScript.Shell").Run "wsl.exe -d __DISTRO__ --exec sleep infinity", 0, False
