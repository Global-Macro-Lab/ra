# GML Research Assistant Program: website

The public website of the Global Macro Lab's Research Assistant Program at Johns Hopkins. It holds no student data.

## How the site stays current

- **Projects** come from the projects file (file 04), a Word file the project leads edit on OneDrive. Three times a day (about 8 am, 1 pm and 6 pm Eastern) a GitHub job downloads it through a view link stored as a repository secret, rebuilds the pages when something students would see has changed, checks them, and publishes them.
- **Page texts** live in `content/` (`home.md`, `students.md`, `projects.md`). Edit them here; each change is rebuilt, checked and published by itself.
- **`docs/`** holds the pages as last published. The job writes it; nobody edits it by hand.

## What a coordinator can do

Go to Actions › Website › Run workflow, and choose:

- **check:** run now, as a scheduled run would.
- **undo:** put back the projects page as it was before the last edit of file 04. The page then stays as it is until file 04 changes what students see, or until **resume**. A second undo goes back one more step.
- **publish:** publish now; this also approves an edit the job held back because it would remove several projects at once.

If a run started by one of these buttons turns red, press the same button again: its effect may be live without being recorded, and an alert says so.

## Alerts and notes

- Each problem opens one issue labelled `website-alert`, with the action it asks for; the issue closes by itself once a run works again.
- Every publish adds a comment to the pinned issue "Website updates".

## Checks before anything goes live

The projects table keeps its six columns (Code, Project, Lead, Research topics, Example tasks, Max students). Each project with a lead has a code such as P5 and a name. No edit removes more than two projects at once without approval. Nothing from file 04 reaches the page as raw HTML, as an attribute in curly braces, or as a link other than http(s) or mailto; this is checked on pandoc's own reading of the text. An edit of file 04 changes the projects page only.

## On a computer

`python build.py --docx <file 04> --preview` builds the site into `_site/` and opens it. The tests run with `python -m unittest discover -s tests` (Python 3.13, the packages in `requirements.txt`, pandoc 3.12); they use made-up files only.
