
export default async function handler(req, res) {

    // Prevent caching of private invitation details
    res.setHeader(
        'Cache-Control',
        'private, no-store, no-cache, max-age=0, must-revalidate'
    );

    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.setHeader('X-Robots-Tag', 'noindex, nofollow, noarchive');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'no-referrer');

    const SCRIPT_URL = process.env.GOOGLE_SCRIPT_URL;
    const API_SECRET = process.env.RSVP_API_SECRET;

    // Support existing 32 and 72 character tokens
    const TOKEN_REGEX =
        /^(?:[a-f0-9]{32}|(?:[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}){2})$/i;

    function validToken(token) {
        return typeof token === 'string' &&
            TOKEN_REGEX.test(token);
    }

    if (!SCRIPT_URL || !API_SECRET) {

        console.error('Missing RSVP environment variables.');

        return res.status(500).json({
            success: false,
            message: 'RSVP service is temporarily unavailable.'
        });
    }

    try {

        let payload;

        // =====================================
        // GET: Retrieve personalised invitation
        // =====================================

        if (req.method === 'GET') {

            const { token } = req.query;

            if (!validToken(token)) {

                return res.status(400).json({
                    success: false,
                    message: 'Invalid invitation link. Please contact the host.'
                });
            }

            payload = {
                action: 'getGuest',
                token: token
            };

        // =====================================
        // POST: Submit or update RSVP
        // =====================================

        } else if (req.method === 'POST') {

            const {
                token,
                status,
                adults,
                children
            } = req.body || {};

            if (!validToken(token)) {

                return res.status(400).json({
                    success: false,
                    message: 'Invalid invitation link.'
                });
            }

            if (!['Attending', 'Declined'].includes(status)) {

                return res.status(400).json({
                    success: false,
                    message: 'Invalid attendance status.'
                });
            }

            const adultCount =
                status === 'Declined' ? 0 : adults;

            const childCount =
                status === 'Declined' ? 0 : children;

            if (
                !Number.isSafeInteger(adultCount) ||
                !Number.isSafeInteger(childCount) ||
                adultCount < 0 ||
                childCount < 0 ||
                !Number.isSafeInteger(adultCount + childCount) ||
                (
                    status === 'Attending' &&
                    adultCount + childCount === 0
                )
            ) {

                return res.status(400).json({
                    success: false,
                    message: 'Invalid guest count.'
                });
            }

            payload = {
                action: 'submitRsvp',
                token: token,
                status: status,
                adults: adultCount,
                children: childCount
            };

        } else {

            res.setHeader('Allow', 'GET, POST');

            return res.status(405).json({
                success: false,
                message: 'Method not allowed.'
            });
        }

        // =====================================
        // Communicate with Google Apps Script
        // =====================================

        const response = await fetch(SCRIPT_URL, {

            method: 'POST',

            headers: {
                'Content-Type': 'application/json'
            },

            redirect: 'follow',

            signal: AbortSignal.timeout(25000),

            body: JSON.stringify({
                ...payload,
                secret: API_SECRET
            })

        });

        // Log technical information without exposing
        // guest details, tokens or API secrets

        console.log('Google HTTP Status:', response.status);

        console.log(
            'Google Content Type:',
            response.headers.get('content-type')
        );

        if (!response.ok) {

            throw new Error(
                `Google Apps Script HTTP error: ${response.status}`
            );
        }

        let result;

        try {

            result = await response.json();

        } catch {

            throw new Error(
                'Google Apps Script returned an invalid JSON response.'
            );
        }

        // =====================================
        // Handle invalid invitation or RSVP error
        // =====================================

        if (!result || result.success !== true) {

            const message = result?.message;

            if (message === 'Unauthorized request.') {

                throw new Error(
                    'Google Apps Script authentication failed.'
                );
            }

            const publicErrors = [
                'Invalid invitation link.',
                'Invitation not found.',
                'RSVP has closed.',
                'Please select your attendance.',
                'Please enter valid guest counts.',
                'Please enter at least one guest.'
            ];

            return res.status(400).json({
                success: false,
                message: publicErrors.includes(message)
                    ? message
                    : 'Unable to process RSVP. Please contact the host.'
            });
        }

        // =====================================
        // Return private invitation details
        // Only after successful token validation
        // =====================================

        if (req.method === 'GET') {

            const guest = result.guest;

            if (!guest || !guest.name || !guest.event) {

                throw new Error(
                    'Guest or event information is missing.'
                );
            }

            return res.status(200).json({
                success: true,

                guest: {
                    name: guest.name,
                    status: guest.status,
                    adults: guest.adults,
                    children: guest.children,
                    closed: guest.closed,

                    event: {
                        name: guest.event.name,
                        title: guest.event.title,
                        date: guest.event.date,
                        time: guest.event.time,
                        venue: guest.event.venue,
                        deadline: guest.event.deadline
                    }
                }
            });
        }

        // Successful RSVP submission

        return res.status(200).json({
            success: true,
            message: 'RSVP successfully saved.'
        });

    } catch (error) {

        console.error('RSVP API error:', error.message);

        return res.status(502).json({
            success: false,
            message: 'Unable to process RSVP. Please try again.'
        });
    }
}
