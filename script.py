from apiclient import discovery
from httplib2 import Http
from oauth2client import client, file, tools
import json
import random
import xlsxwriter
import os
import colorama
BODY_SCOPES = "https://www.googleapis.com/auth/forms.body.readonly"
RESPONSES_SCOPES = "https://www.googleapis.com/auth/forms.responses.readonly"
DISCOVERY_DOC = "https://forms.googleapis.com/$discovery/rest?version=v1"

store = file.Storage("token.json")
creds = None
if not creds or creds.invalid:
  flow = client.flow_from_clientsecrets("client_secrets.json", [BODY_SCOPES, RESPONSES_SCOPES])
  creds = tools.run_flow(flow, store)
service = discovery.build(
    "forms",
    "v1",
    http=creds.authorize(Http()),
    discoveryServiceUrl=DISCOVERY_DOC,
    static_discovery=False,
)

# Prints the title of the sample form:
form_id = "14K2Ru8jrlUh1fxqKzM0gRxv_POAFh6gvb5XcJh6dx8g"
form_body = service.forms().get(formId=form_id).execute()
responses = service.forms().responses().list(formId=form_id).execute()
question_ids = []
question_names = {}
# print(form_body.items())
for question in form_body["items"]:
    # print(question)
    if "Eid El Etihad Carnival Raffle Draw Registration" not in question["title"]:
        question_names[question["title"]] = question["questionItem"]["question"]["questionId"]
        question_ids.append(question["questionItem"]["question"]["questionId"])
# print()
# print()
cat1 = []
cat2 = []
cat3 = []
for response in responses["responses"]:
    # print(response)
    if response["answers"]["5886ab86"]["textAnswers"]["answers"][0]["value"] == "Student":
        if int(response["answers"]["7f540f50"]["textAnswers"]["answers"][0]["value"]) < 7:
            cat1.append({'id':response["answers"]["0ea79abe"]["textAnswers"]["answers"][0]["value"], 'name': response["answers"]["3de2421e"]["textAnswers"]["answers"][0]["value"]})
        elif int(response["answers"]["7f540f50"]["textAnswers"]["answers"][0]["value"]) >= 7:
            cat2.append({'id':response["answers"]["0ea79abe"]["textAnswers"]["answers"][0]["value"], 'name': response["answers"]["3de2421e"]["textAnswers"]["answers"][0]["value"]})
    elif response["answers"]["5886ab86"]["textAnswers"]["answers"][0]["value"] == "Parent":
        cat2.append({'id':response["answers"]["480e3be0"]["textAnswers"]["answers"][0]["value"], 'name': response["answers"]["3de2421e"]["textAnswers"]["answers"][0]["value"]})
    elif response["answers"]["5886ab86"]["textAnswers"]["answers"][0]["value"] == "Staff":
        cat3.append({'id':response["answers"]["248c5c2b"]["textAnswers"]["answers"][0]["value"], 'name': response["answers"]["3de2421e"]["textAnswers"]["answers"][0]["value"]})
cat1_filtered = []
cat2_filtered = []
cat3_filtered = []
for user in cat1:
    found = False
    for item in cat1_filtered:
        if str(user["id"]).lower() == str(item["id"]).lower() or str(user["name"]).lower() == str(item["name"]).lower():
            found = True
    if found == False:
        cat1_filtered.append(user)
for user in cat2:
    found = False
    for item in cat2_filtered:
        if str(user["id"]).lower() == str(item["id"]).lower() or str(user["name"]).lower() == str(item["name"]).lower():
            found = True
    if found == False:
        cat2_filtered.append(user)
for user in cat3:
    found = False
    for item in cat3_filtered:
        if str(user["id"]).lower() == str(item["id"]).lower() or str(user["name"]).lower() == str(item["name"]).lower():
            found = True
    if found == False:
        cat3_filtered.append(user)


print("\nCategory 1:\n")
print(colorama.Fore.YELLOW)
print(json.dumps(cat1_filtered))
print(colorama.Fore.RESET)
cat1_confirm = input("Please Confirm category 1 (if no errors, press enter, otherwise paste json): ")
if cat1_confirm != "":
    cat1_filtered = json.loads(cat1_confirm)

print("\nCategory 2:\n")
print(colorama.Fore.YELLOW)
print(json.dumps(cat2_filtered))
print(colorama.Fore.RESET)
cat2_confirm = input("Please Confirm category 2 (if no errors, press enter, otherwise paste json): ")
if cat2_confirm != "":
    cat2_filtered = json.loads(cat2_confirm)

print("\nCategory 3:\n")
print(colorama.Fore.YELLOW)
print(json.dumps(cat3_filtered))
print(colorama.Fore.RESET)
cat3_confirm = input("Please Confirm category 3 (if no errors, press enter, otherwise paste json): ")
if cat3_confirm != "":
    cat1_filtered = json.loads(cat3_confirm)


winner_count_cat1 = int(input(colorama.Fore.RESET + "How many winners for category 1: " + colorama.Fore.BLUE))
winner_count_cat2 = int(input(colorama.Fore.RESET + "How many winners for category 2: " + colorama.Fore.BLUE))
winner_count_cat3 = int(input(colorama.Fore.RESET + "How many winners for category 3: " + colorama.Fore.BLUE))
cat1_winners = []
cat2_winners = []
cat3_winners = []
for i in range(winner_count_cat1):
    choice = random.choice(cat1_filtered)
    cat1_winners.append(choice)
    cat1_filtered.remove(choice)
for i in range(winner_count_cat2):
    choice = random.choice(cat2_filtered)
    cat2_winners.append(choice)
    cat2_filtered.remove(choice)
for i in range(winner_count_cat3):
    choice = random.choice(cat3_filtered)
    cat3_winners.append(choice)
    cat3_filtered.remove(choice)
try:
    os.remove("Eid Al Etihad Raffle Winners.xlsx")
except:
    print("File not found, creating...")
workbook = xlsxwriter.Workbook('Eid Al Etihad Raffle Winners.xlsx')
worksheet = workbook.add_worksheet()
format = workbook.add_format({ 'bg_color': '#5081BB','font_color': '#FFFFFF'})
format2 = workbook.add_format({ 'bg_color': '#cf1818','font_color': '#FFFFFF'})
format3 = workbook.add_format({ 'bg_color': '#2fdc1c','font_color': '#000000'})
row = 0
col = 0
worksheet.set_column("A:A", 25)
worksheet.set_column("C:C", 25)
worksheet.set_column("E:E", 25)
worksheet.write(row,col,"Students KG - GR 6", format)
for winner in cat1_winners:
    worksheet.write(row+1, col, winner['name'])
    row += 1
col += 2
row = 0
worksheet.write(row, col, "Students GR 7 - 12 and Parents", format2)
for winner in cat2_winners:
    worksheet.write(row+1, col, winner['name'])
    row += 1
col += 2
row = 0
worksheet.write(row, col, "Staff", format3)
for winner in cat3_winners:
    worksheet.write(row+1, col, winner['name'])
    row += 1

workbook.close()