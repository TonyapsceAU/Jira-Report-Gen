專案：UGCS APWMS
Project Key：UGCS

# Setup and user manue
    dev 
        pip install -r requirements.txt
    build
        python -m PyInstaller --onefile --windowed --name "Jira Report Generater" main.py


# road map
    readme 
        instructions
            jira account - account setting
            security
            api tokens - create and manage token
            create api token
            enter name and set a expire date (maximen is 1 year)
            copy and save token in a secure place(can not be re-cover, if lost its lost)
            download jira-report-gen.zip
            unzip and doeble click jira report generater.exe
            fill in your jira email account and your token(only have to do once)
            click generate report
            wait

    ui:  cursor not working, have a text area under the button to show the logs
    font use Calibri(body)
