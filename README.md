README

These two programs function as a CRM and scheduler for music lessons within a school. 

‘pupil_manager.py’ draws pupil records from a master list, which contains all details about a child, such as their school email address and that of their coach (pastoral point of contact) .This allows the user to quickly gather all the information they need about a pupil and store it in an easily-accessible format.

Users then assign different tags to a pupil, such as the instrument they play, using the ‘category’ and ‘group’ managers. This information is added to the tracking database, along with all the other information brought through from the master database, and can be written to a spreadsheet using the Export function.

Critically, this data includes the Unique Pupil Number identifier (UPN) used throughout all data management within the school. This allows the user to provide data-driven insights for reports on attendance, diversity, and representation.

Schedule creation

‘schedule_builder.py’ loads the information saved by the manager and uses it to create a weekly lesson schedule. The user chooses which days and times are available for tuition by selecting periods in the week (these can be split, first- or second-half, depending on whether the entire period is available). The user then selects which instruments to schedule and hits ‘Generate Schedule’, which writes the draft schedule into a spreadsheet.

Scheduling logic

Instrument lessons happen during regular lesson time, and as such should be scheduled to have a minimal impact on the child’s learning. To do this, every pupil’s school timetable is saved as a .json file. 

Each lesson is assigned a weight:

Default -3
STEM subjects -2
PE (held in a different part of school) -5. 

When a schedule is generated, the program uses Hungarian assignment logic to find the best possible score for all pupils, given the times available. 

Pupils should not miss the same lesson week after week, so finalised schedules are written into memory within the UI. This applies an exponential penalty to lessons that are missed more than once, so the scheduler should strongly avoid repeat hits to the same subject.

Manual overrides and blocks

While the general logic holds for 95% of pupils, there are edge cases which require custom intervention:

Manual overrides allows the user to specify what type of lesson a pupil should be given and when. This allows pupils who require a recurring slot at the same time each week (for those with special needs, for instance), to be allocated it consistently. 
Blocks restrict the options the main logic can apply, essentially preventing it from making certain choices. This can be applied per-pupil or to entire year groups, and to specific days, times or periods: 
A pupil who is falling behind in English can be prevented from missing any English lessons.
If Year 10 are on a field trip on Wednesday, the user can prevent lessons being scheduled while they are away.

Save/load configs

Once a general configuration is created, users write them into memory as a config file. This saves the chosen days/periods, selected instruments and all manual overrides and block rules. Users can create and re-use custom configurations from one week to the next, and quickly generate schedules for different teachers. 

The drum teacher works Thursday and Friday mornings, so the user creates a config file that selects those days/times, selects drum and percussion lessons, and schedules the Percussion group for a Friday lunchtime lesson.

When this teacher needs to alter their working pattern due to an INSET day, the user retrieves the normal configuration, switches the Friday to a Wednesday instead, but leaves all other settings untouched. 


Group management

Many pupils have lessons in groups, and this is supported via the Group Manager function. Pupils are assigned either an Individual Lesson tag or a Group tag, and each tag is given an instrument associated with it. This lets the system know which groups to schedule:

Adam, Brenda and Charlie are part of the Piano Beginners group, assigned the Piano tag.
Adam is also assigned the Drums (Individual) tag.
When the user schedules Drum lessons Adam will be given an individual slot, but when Piano lessons are scheduled he will be assigned a space alongside Brenda and Charlie. 
Pupils who study the same instrument both individually and in a group (such as a singer who is in a choir), are assigned to the ensemble lesson in the group manager and a solo lesson within the manual overrides manager. They are automatically scheduled in their group and force-assigned a separate solo lesson.

Quick start

Install dependencies: pip install -r requirements.txt
Manage the roster (optional): python pupil_manager.py
Build a schedule: python schedule_builder.py

