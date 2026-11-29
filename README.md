# Clinic EMR

A patient chart for dialysis clinics, built automatically from the clinic's own shared folder of extracts
(N7 exports, lab captures, medication lists, patient files). It runs on the clinic PC, reads the shared folder
by itself and never changes anything in it. No patient data is in this repository.

**Author:** Ali Dahouk. Every release (`ClinicEMR.zip`) is digitally signed by the author; the installer
checks the signature and refuses a package that was changed by anyone else.

## Install (Windows, no admin rights needed)
1. Download `installer/Install Clinic EMR.bat` and `installer/install_clinic_emr.ps1` into one folder
   (optionally put `ClinicEMR.zip` next to them).
2. Double-click **Install Clinic EMR.bat**. It installs Python if needed, checks the author's signature,
   installs Clinic EMR, creates the desktop shortcut and opens it.
3. The **setup wizard** asks for: the clinic name, the shared folder, the Excel that lists the clinic's
   patients (any layout - you pick the ID column), the folder where lab captures are saved, and optionally
   the WeCare login. Change it any time with the ⚙ button.

Run the installer again to update; data, settings and logins are kept (`%USERPROFILE%\ClinicEMRData`).

**Updates are automatic:** once a day Clinic EMR checks GitHub for a newer version. It installs it only if it carries
the author's digital signature (anything else is refused), keeps all settings, patients and logins, and restarts by
itself. To check at once: ⚙ (setup) → "check now".

**Remove / start over:** run **Uninstall Clinic EMR.bat**. It stops Clinic EMR and removes the program and its
shortcuts; type YES when asked to also delete the clinic's data (settings, patients, logins). Then run
**Install Clinic EMR.bat** to install it again from the beginning.

**Two clinics on one PC:** run **Install another clinic.bat** and type the other clinic's name. It gets its own
program folder, data, settings, logins and desktop shortcut ("Clinic EMR - name"); the first clinic is not touched.

## What it looks like
The screenshots use a made-up clinic and made-up patients.

**1. The installer** downloads Clinic EMR and checks the author's digital signature before installing.

![Installer](docs/screenshots/1-installer.png)

**2. Clinic name.** The green badge shows the copy is the author's signed, unchanged release.

![Setup - clinic name](docs/screenshots/2-clinic-name.jpg)

**3. Shared folder** where the team saves the extracts (read only, nothing there is changed).

![Setup - shared folder](docs/screenshots/3-shared-folder.jpg)

**4. Patient list:** any Excel with patient IDs. The columns are recognised by themselves; tick which statuses mean an active patient.

![Setup - patient list](docs/screenshots/4-patient-list.jpg)

**5. Lab captures folder** (and optionally N7 lab exports and score cards).

![Setup - lab captures](docs/screenshots/5-lab-captures.jpg)

**6. WeCare** (optional): the clinic's WeCare address, then each user signs in with their own login.

![Setup - WeCare](docs/screenshots/6-wecare.jpg)

**7. Finish:** a summary of the answers.

![Setup - finish](docs/screenshots/7-finish.jpg)

**8. The census** fills in by itself from the shared folder.

![Census](docs/screenshots/8-census.jpg)

## Notes
- Logins (WeCare) are stored encrypted with Windows (DPAPI) on the PC only.
- Lab-company integration is enabled per clinic with an activation code from the author.
