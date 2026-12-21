# Team Guide - ERP Migration Assistant (Windows)

## A. Project owner: put the project on Git (one time)
Create an empty repository on GitHub / GitLab / Azure DevOps (no README), then in this folder:

    git init
    git add .
    git commit -m "Initial version"
    git branch -M main
    git remote add origin <YOUR-REPO-URL>
    git push -u origin main

## B. Project owner: publish a change (every time you improve the app)
    git add .
    git commit -m "Short description of what changed"
    git push

Test first: `venv\Scripts\python tests\test_models.py` must print ALL PASSED.
Team members then just run **update.bat** - nothing else.

## C. Team member: first-time setup
1. Install Python 3.10+ (python.org, tick "Add Python to PATH") and Git (git-scm.com).
2. Open Command Prompt where you want the app, then:

       git clone https://github.com/nvailabs/NEW_ERP.git
       cd erp_migration_assistant

3. Double-click **install.bat**. It creates the environment, installs packages, runs a self-test,
   and puts two icons on your Desktop: **ERP Migration Assistant** (start) and **Update ERP Migration Assistant**.

## D. Team member: daily use
Double-click the **desktop icon**. A black window opens (keep it open) and the app opens in your browser.
Close the black window to stop the app.

## E. Team member: getting updates
When the owner says there is a new version, double-click the **Update ERP Migration Assistant** desktop icon.
It downloads the changes, updates packages and re-runs the self-test. Then use the desktop icon as usual.

## F. Rules
* Do not edit files inside the app folder - changes there will block updates.
* Company data files (.xlsx/.csv) are ignored by Git on purpose - never commit them.
* If install.bat or update.bat shows [ERROR], send a screenshot to the project owner.

## G. If the desktop icon is deleted
Run `powershell -ExecutionPolicy Bypass -File create_shortcut.ps1` in the app folder.
