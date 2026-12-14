
def create_google_form_with_retry(
    title: str,
    questions: list[dict],
    max_attempts: int = 5
) -> tuple[str, str]:

    last_err = None

    for attempt in range(max_attempts):
        try:
            # Osvježi vjerodajnice prije svakog pokušaja
            creds = get_fresh_credentials()

            forms_srv = build(
                "forms",
                "v1",
                credentials=creds,
                cache_discovery=False
            )

            return create_google_form(
                forms_srv,
                title,
                questions
            )

        except HttpError as e:
            status = e.resp.status

            # Ne ponavljaj zahtjeve koji nisu privremene greške
            if status not in (429, 500, 502, 503, 504):
                raise

            last_err = e

        except (
            ssl.SSLError,
            requests.exceptions.SSLError,
            requests.exceptions.ConnectionError,
            OSError,
        ) as e:
            last_err = e
            get_forms_service.clear()

        if attempt < max_attempts - 1:
            wait_time = min(5 * (2 ** attempt), 30)
            time.sleep(wait_time)

    raise last_err
