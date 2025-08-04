import pandas as pd
import re

#load Excel file
file_path = "Program Inventory (NSERC).xlsx" #change if needed
sheet_name = "NSERC Project Inventory" #change if needed

#load sheet
df = pd.read_excel(file_path, sheet_name=sheet_name)

#list of neuro keywords for filtering
keywords = [
    "demyelinat", "remyelinat", "glymphatic", "addiction", "ADHD", "aging", "Alzheimer",
    "anxiété", "anxiety", "autism", "brain", "cereb", "cognition", "cognitique", "cognitive",
    "connectome", "consciousness", "cortex", "cranial", "dementia", "depression", "dépression",
    "EEG", "emotion", "émotion", "epilep", "geriatric", "glioblastoma", "glioma", "glymphatic",
    "hippocampus", "insomnia", "mémoire", "memory", "mental health", "mental illness",
    "mobility", "motor control", "fMRI", "multiple sclerosis", "nerve", "neur", "optogenetics",
    "Parkinson", "posttraumatic stress disorder", "post-traumatic stress disorder", "psychiatri",
    "PTSD", "santé mentale", "seizure", "seniors", "sensorimoteur", "sensory-motor", "sleep",
    "spatial navigation", "spinal", "spine", "stroke", "suicid", "synap", "trouble d’apprentissage"
]

#combine keywords into case-insensitive regular expression
pattern = re.compile("|".join(re.escape(k) for k in keywords), re.IGNORECASE)

#check project names in designated column
title_column = 1 #my project names were in column B (column 1 in 0-indexed Python)

#filter rows based on keyword match
matches = df[df[title_column].astype(str).str.contains(pattern, na=False)]
non_matches = df[~df[title_column].astype(str).str.contains(pattern, na=False)]

#save both results to Excel
matches.to_excel("Filtered_Projects.xlsx", index=False, header=False)
non_matches.to_excel("Discarded_Projects.xlsx", index=False, header=False)

print(f"{len(matches)} projects matched. Output files created.")