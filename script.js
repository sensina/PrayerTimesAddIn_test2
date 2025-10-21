function changeLanguage() {
  const lang = document.getElementById("language").value;
  const title = document.getElementById("title");
  const label = document.querySelector("label[for='duration']");
  const button = document.querySelector("button");

  if (lang === "de") {
    title.textContent = "Gebetszeiten Kalender";
    label.textContent = "Dauer des Gebets (Minuten):";
    button.textContent = "Gebetszeiten eintragen";
  } else if (lang === "tr") {
    title.textContent = "Namaz Vakitleri Takvimi";
    label.textContent = "Namaz süresi (dakika):";
    button.textContent = "Namaz vakitlerini ekle";
  } else {
    title.textContent = "Prayer Times Calendar";
    label.textContent = "Prayer duration (minutes):";
    button.textContent = "Add prayer times";
  }
}

function getLocationAndFetchTimes() {
  navigator.geolocation.getCurrentPosition(position => {
    const lat = position.coords.latitude;
    const lon = position.coords.longitude;
    const duration = parseInt(document.getElementById("duration").value);

    fetch(`https://api.aladhan.com/v1/timings?latitude=${lat}&longitude=${lon}&method=2`)
      .then(response => response.json())
      .then(data => {
        const times = data.data.timings;
        for (const prayer in times) {
          createOutlookEvent(prayer, times[prayer], duration);
        }
      });
  });
}

function createOutlookEvent(prayer, time, duration) {
  const [hour, minute] = time.split(":");
  const start = new Date();
  start.setHours(parseInt(hour));
  start.setMinutes(parseInt(minute));

  const end = new Date(start.getTime() + duration * 60000);

  Office.context.mailbox.item.calendar.createAsync({
    subject: prayer,
    start: start,
    end: end,
    location: "Gebet",
    body: { contentType: "HTML", content: `${prayer} Gebet` }
  }, function (asyncResult) {
    if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
      console.log(`${prayer} erfolgreich eingetragen.`);
    }
  });
}
