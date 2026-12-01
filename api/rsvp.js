
export default async function handler(req, res) {

    res.setHeader('Cache-Control', 'no-store');

    const SCRIPT_URL = process.env.GOOGLE_SCRIPT_URL;
    const API_SECRET = process.env.RSVP_API_SECRET;

    if (!SCRIPT_URL || !API_SECRET) {
        return res.status(500).json({
            success: false,
            message: 'Server configuration is missing.'
        });
    }

    try {

        let payload;

        // Retrieve guest details
        if (req.method === 'GET') {

            const { token } = req.query;

            if (!token || typeof token !== 'string') {
                return res.status(400).json({
                    success: false,
                    message: 'Invalid invitation link.'
                });
            }

            payload = {
                action: 'getGuest',
                token: token
            };

        // Submit RSVP
        } else if (req.method === 'POST') {

            const { token, status, adults, children } =
                req.body || {};

            if (!token || typeof token !== 'string') {
                return res.status(400).json({
                    success: false,
                    message: 'Invalid invitation token.'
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
                (status === 'Attending' &&
                    adultCount + childCount === 0)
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

        // Communicate with Google Apps Script
        const response = await fetch(SCRIPT_URL, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            redirect: 'follow',
            body: JSON.stringify({
                ...payload,
                secret: API_SECRET
            })
        });

        if (!response.ok) {
            throw new Error('Google Apps Script request failed.');
        }

        const result = await response.json();

        return res.status(result.success ? 200 : 400)
            .json(result);

    } catch (error) {

        console.error('RSVP API error:', error.message);

        return res.status(502).json({
            success: false,
            message: 'Unable to process RSVP. Please try again.'
        });
    }
}
